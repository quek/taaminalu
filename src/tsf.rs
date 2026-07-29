//! TSF (Text Services Framework) テキストストア。
//!
//! # 設計: ミラー文書方式
//!
//! `GetText` / `GetEndACP` / `GetSelection` が返す文書は、alacritty のグリッドを
//! その場で読んだものではなく、**このモジュールが保持するミラー ([`MirrorDoc`])** である。
//!
//! グリッドを直接読むと、PTY リーダースレッドがいつでも内容を書き換えるため
//! 以下の TSF 契約を破る:
//!
//! - ロック付与中（`OnLockGranted` の内側）にドキュメントが変化してはならない
//! - `OnTextChange` で通知した変更範囲と、`GetText` が返す実内容が一致していなければならない
//!
//! 破ると `textinputframework.dll` が `E_UNEXPECTED` で fail-fast し、プロセスが即死する
//! （例外コード `0x00000675` = `ERROR_FAIL_FAST_EXCEPTION`）。
//!
//! そのためミラーの grid 由来部分を更新するのは [`TsfContext::notify_change`] だけとし、
//! 「ミラー更新 → 通知」の順を守る（Chromium `tsf_text_store.cc` と同じ方針）。

use std::collections::VecDeque;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Arc, Mutex};

use windows::core::*;
use windows::Win32::Foundation::*;
use windows::Win32::Graphics::Gdi::{ClientToScreen, InvalidateRect, ScreenToClient};
use windows::Win32::UI::TextServices::*;
use windows::Win32::UI::WindowsAndMessaging::GetClientRect;

use crate::app::App;

/// 共有 TSF シンク（TextStore と外部通知コードの両方からアクセス）
pub struct SharedSink {
    pub sink: Option<ITextStoreACPSink>,
    pub mask: u32,
}

// --- Composition 状態 ---

/// 共有 composition 状態（TextStore, TsfContext, window から参照）
pub struct CompositionState {
    pub composing: bool,
    pub preedit: String,
    /// 変換 composition 開始時に検出した、消去すべき既存文字数。
    /// SetText(acpstart, acpend) で acpend > acpstart なら置換操作。
    /// OnEndComposition でこの数だけバックスペースを送ってから確定テキストを送信する。
    pub chars_to_erase: usize,
    /// 確定したがまだ PTY エコーで grid に反映されていない確定文字（エコー待ちオーバーレイ）。
    /// grid のカーソル前 `pending_erase` 文字を `pending_text` で置換して IME に見せ、
    /// grid にエコーされたら（reconcile_pending で検出）解除する。
    pub pending_erase: usize,
    pub pending_text: String,
}

impl CompositionState {
    fn new() -> Self {
        Self {
            composing: false,
            preedit: String::new(),
            chars_to_erase: 0,
            pending_erase: 0,
            pending_text: String::new(),
        }
    }

    /// OnStartComposition: composition 開始。
    /// pending_text は維持する（直前の確定がエコー前なら、その上に新しい preedit を
    /// 重ねて「ねこ」のような連続入力を正しく見せるため）。
    pub fn start(&mut self) {
        self.composing = true;
        self.chars_to_erase = 0;
    }

    /// SetText (composing 中): preedit の ACP 範囲を編集 + 置換検出
    ///
    /// `base_cursor_acp`: preedit 開始位置（pending 適用後のカーソル ACP）。
    /// MS IME は各文字を個別の ACP 範囲で挿入するため、preedit 全体の上書きではなく
    /// 範囲編集が必要。
    pub fn set_text(&mut self, text: &str, acpstart: i32, acpend: i32, base_cursor_acp: i32) {
        // acpstart が preedit 領域の前（ベーステキスト内）にある場合は、
        // PTY に送信済みのテキストを含む置換操作。
        if acpstart < base_cursor_acp {
            if self.chars_to_erase == 0 {
                self.chars_to_erase = (base_cursor_acp - acpstart) as usize;
            }
            self.preedit = text.to_string();
            return;
        }

        // preedit 内のオフセット（UTF-16 コードユニット単位）
        let offset_start = (acpstart - base_cursor_acp) as usize;
        let offset_end = (acpend - base_cursor_acp) as usize;

        // UTF-16 オフセット → preedit 文字列のバイトオフセットに変換
        let preedit_utf16: Vec<u16> = self.preedit.encode_utf16().collect();
        let byte_start =
            String::from_utf16_lossy(&preedit_utf16[..offset_start.min(preedit_utf16.len())]).len();
        let byte_end =
            String::from_utf16_lossy(&preedit_utf16[..offset_end.min(preedit_utf16.len())]).len();

        // 範囲 [byte_start..byte_end] を text で置換
        let mut new_preedit = String::with_capacity(self.preedit.len() + text.len());
        new_preedit.push_str(&self.preedit[..byte_start]);
        new_preedit.push_str(text);
        if byte_end <= self.preedit.len() {
            new_preedit.push_str(&self.preedit[byte_end..]);
        }
        self.preedit = new_preedit;
    }

    /// OnEndComposition: composition 終了。PTY に送るバイト列を返す。
    /// 確定文字は「エコー待ちオーバーレイ」(pending_erase/pending_text) として保持し、
    /// grid にエコーされるまで GetText に重ねて見せる。
    pub fn end(&mut self) -> Vec<u8> {
        self.composing = false;
        let preedit = std::mem::take(&mut self.preedit);
        let erase = self.chars_to_erase;
        self.chars_to_erase = 0;

        if !preedit.is_empty() {
            self.merge_pending(erase, &preedit);
        }

        let mut output = Vec::new();
        if !preedit.is_empty() {
            // 置換対象の既存文字をバックスペースで消去
            output.extend(std::iter::repeat_n(0x7fu8, erase));
            output.extend(preedit.as_bytes());
        }
        output
    }

    /// 確定テキストをエコー待ちオーバーレイに畳み込む。
    ///
    /// 直前の確定がまだ grid にエコーされていない場合、それを捨てずに繋ぐ。
    /// 捨てると「ね」確定 →「こ」確定で TSF に見せる文書が "ねこ" から "こ" に縮み、
    /// 通知していない文書変化＝契約違反になる。
    fn merge_pending(&mut self, erase: usize, text: &str) {
        let pending: Vec<u16> = self.pending_text.encode_utf16().collect();
        if erase <= pending.len() {
            // 消去が pending の内側で収まる
            let keep = pending.len() - erase;
            let mut merged = String::from_utf16_lossy(&pending[..keep]);
            merged.push_str(text);
            self.pending_text = merged;
        } else {
            // pending を食い尽くし、grid 側の文字まで消す
            self.pending_erase += erase - pending.len();
            self.pending_text = text.to_string();
        }
    }

    /// grid のカーソル前テキストに確定文字（pending_text）が現れていたら、
    /// エコー完了とみなしてオーバーレイを解除する。
    pub fn reconcile_pending(&mut self, base_before_cursor: &[u16]) {
        if self.pending_text.is_empty() {
            return;
        }
        let pending: Vec<u16> = self.pending_text.encode_utf16().collect();
        if base_before_cursor.ends_with(&pending) {
            self.pending_erase = 0;
            self.pending_text.clear();
        }
    }
}

// --- ミラー文書 ---

/// TSF に見せる文書の正本。
///
/// `base` は grid 由来の素のテキストで、更新は [`TsfContext::notify_change`] のみ
/// （composition 中は凍結される）。`text` はそこに pending と preedit を重ねたもので、
/// `GetText` / `GetEndACP` / `GetSelection` が返すのは常にこれ。
#[derive(Default)]
struct MirrorDoc {
    /// grid 由来の素のテキスト（UTF-16）
    base: Vec<u16>,
    /// base 上のカーソル ACP
    base_sel: usize,
    /// base に pending / preedit を重ねた、TSF に見せる最終テキスト
    text: Vec<u16>,
    /// text 上のカーソル ACP
    sel: usize,
}

impl MirrorDoc {
    /// base + composition から text / sel を組み立て直す。
    fn rebuild(&mut self, comp: &CompositionState) {
        // バッファを使い回すため一旦取り出して書き戻す
        let mut text = std::mem::take(&mut self.text);
        self.sel = build_overlay(&self.base, self.base_sel, comp, &mut text);
        self.text = text;
    }

    /// preedit の基準点 ACP（pending 適用後・preedit を含まないカーソル位置）
    fn preedit_base(&self, comp: &CompositionState) -> usize {
        let sel = self.base_sel.min(self.base.len());
        sel.saturating_sub(comp.pending_erase) + comp.pending_text.encode_utf16().count()
    }
}

/// base に pending（確定エコー待ち）と preedit（変換中）を重ねて `out` に組み立て、
/// 組み立て後のカーソル ACP を返す。どちらもカーソル前を置換する形で重なる。
fn build_overlay(
    base: &[u16],
    base_sel: usize,
    comp: &CompositionState,
    out: &mut Vec<u16>,
) -> usize {
    out.clear();
    let sel = base_sel.min(base.len());

    // pending: カーソル前 pending_erase 個を pending_text で置換
    let cut = sel.saturating_sub(comp.pending_erase);
    out.extend_from_slice(&base[..cut]);
    out.extend(comp.pending_text.encode_utf16());
    let mut cursor = out.len();

    // preedit: composition 中はさらに chars_to_erase 個を preedit で置換
    if comp.composing {
        let cut = cursor.saturating_sub(comp.chars_to_erase);
        out.truncate(cut);
        out.extend(comp.preedit.encode_utf16());
        cursor = out.len();
    }

    out.extend_from_slice(&base[sel..]);
    cursor
}

/// 旧テキストと新テキストの差分範囲を UTF-16 ACP で算出（前方/後方スキャン、Chromium 方式）。
/// 戻り値は (acpStart, acpOldEnd, acpNewEnd)。
fn text_diff(old: &[u16], new: &[u16]) -> (i32, i32, i32) {
    let mut start = 0usize;
    let min_len = old.len().min(new.len());
    while start < min_len && old[start] == new[start] {
        start += 1;
    }
    let (mut old_end, mut new_end) = (old.len(), new.len());
    while old_end > start && new_end > start && old[old_end - 1] == new[new_end - 1] {
        old_end -= 1;
        new_end -= 1;
    }
    (start as i32, old_end as i32, new_end as i32)
}

// --- ドキュメントロック ---

/// ドキュメントロックの状態。
///
/// TSF の契約（Document Locks）:
/// - 非ロック時のみロックを付与できる
/// - ロック中の同期要求は `TS_E_SYNCHRONOUS`
/// - ロック中の非同期要求はキューに積んで `TS_S_ASYNC` を返し、
///   `OnLockGranted` から復帰した後に付与する
#[derive(Default)]
struct LockState {
    /// 現在のロック種別。0 = 非ロック、`TS_LF_READ` / `TS_LF_READWRITE`
    current: u32,
    /// 保留中の非同期ロック要求
    queued: VecDeque<u32>,
}

impl LockState {
    /// ロック要求を捌く。
    /// `Ok(kind)` なら即時付与（kind は `OnLockGranted` に渡す値で `TS_LF_SYNC` を含まない）。
    /// `Err(hr)` なら付与せず、その HRESULT を phrSession に返す。
    fn request(&mut self, dwlockflags: u32) -> std::result::Result<u32, HRESULT> {
        let kind = dwlockflags & TS_LF_READWRITE.0;
        if self.current != 0 {
            if dwlockflags & TS_LF_SYNC != 0 {
                return Err(TS_E_SYNCHRONOUS);
            }
            self.queued.push_back(kind);
            return Err(TS_S_ASYNC);
        }
        self.current = kind;
        Ok(kind)
    }

    /// 現在のロックを解放し、保留中の要求があれば次を付与してその種別を返す。
    fn release(&mut self) -> Option<u32> {
        self.current = 0;
        let next = self.queued.pop_front();
        if let Some(kind) = next {
            self.current = kind;
        }
        next
    }

    fn has_read(&self) -> bool {
        self.current & TS_LF_READ.0 != 0
    }

    fn has_write(&self) -> bool {
        self.current & TS_LF_READWRITE.0 == TS_LF_READWRITE.0
    }
}

// --- 共有状態 ---

/// TextStore と TsfContext が共有する状態。
///
/// ロック順序は `lock` → `doc` → `composition`。
/// `app` を取るときは doc / composition を保持しないこと。
pub struct TsfShared {
    sink: Mutex<SharedSink>,
    lock: Mutex<LockState>,
    doc: Mutex<MirrorDoc>,
    composition: Mutex<CompositionState>,
}

impl TsfShared {
    fn new() -> Self {
        Self {
            sink: Mutex::new(SharedSink { sink: None, mask: 0 }),
            lock: Mutex::new(LockState::default()),
            doc: Mutex::new(MirrorDoc::default()),
            composition: Mutex::new(CompositionState::new()),
        }
    }
}

/// UTF-16 長を ACP (i32) に変換する。ターミナル画面が i32 を超えることはないが、
/// 切り捨てや符号反転で TSF に不正な位置を渡さないよう飽和させる。
fn acp_len(text: &[u16]) -> i32 {
    i32::try_from(text.len()).unwrap_or(i32::MAX)
}

/// PCWSTR + 長さ から String を作る（null / 長さ 0 も安全に扱う）
fn read_wide(text: &PCWSTR, cch: u32) -> String {
    if text.is_null() || cch == 0 {
        return String::new();
    }
    let slice = unsafe { std::slice::from_raw_parts(text.0, cch as usize) };
    String::from_utf16_lossy(slice)
}

/// TSF ITextStoreACP + ITfContextOwnerCompositionSink 実装
#[implement(ITextStoreACP, ITfContextOwnerCompositionSink)]
pub struct TextStore {
    app: Arc<Mutex<App>>,
    hwnd: HWND,
    shared: Arc<TsfShared>,
}

impl TextStore {
    pub fn new(app: Arc<Mutex<App>>, hwnd: HWND, shared: Arc<TsfShared>) -> Self {
        Self { app, hwnd, shared }
    }
}

impl TextStore_Impl {
    fn invalidate(&self) {
        unsafe {
            let _ = InvalidateRect(Some(self.hwnd), None, false);
        }
    }

    fn has_read_lock(&self) -> bool {
        self.shared.lock.lock().unwrap().has_read()
    }

    fn has_write_lock(&self) -> bool {
        self.shared.lock.lock().unwrap().has_write()
    }

    /// IME からのテキストをミラーへ反映する。
    ///
    /// composition 中は preedit として、そうでなければ確定エコー待ちとして扱う。
    /// composition 外でも即座にミラーへ反映するのは、PTY エコーを待つ間だけ
    /// 「TSF が SetText で書いた内容」と「GetText が返す内容」が食い違うのを防ぐため。
    ///
    /// 戻り値は composition 中だったか（false なら呼び出し側が PTY へ送る）。
    fn apply_ime_text(&self, text: &str, acpstart: i32, acpend: i32) -> bool {
        let mut doc = self.shared.doc.lock().unwrap();
        let mut comp = self.shared.composition.lock().unwrap();
        let composing = comp.composing;
        if composing {
            let base_acp = doc.preedit_base(&comp) as i32;
            comp.set_text(text, acpstart, acpend, base_acp);
        } else {
            comp.merge_pending(0, text);
        }
        doc.rebuild(&comp);
        composing
    }

    /// preedit 文字列内の UTF-16 オフセットを表示カラム数に変換
    fn preedit_utf16_offset_to_cols(&self, utf16_offset: i32) -> usize {
        let comp = self.shared.composition.lock().unwrap();
        let mut utf16_count = 0i32;
        let mut cols = 0usize;
        for c in comp.preedit.chars() {
            if utf16_count >= utf16_offset {
                break;
            }
            utf16_count += c.len_utf16() as i32;
            cols += if c.is_ascii() { 1 } else { 2 };
        }
        cols
    }
}

// --- ITfContextOwnerCompositionSink ---

impl ITfContextOwnerCompositionSink_Impl for TextStore_Impl {
    fn OnStartComposition(&self, _pcomposition: Ref<ITfCompositionView>) -> Result<BOOL> {
        {
            let mut doc = self.shared.doc.lock().unwrap();
            let mut comp = self.shared.composition.lock().unwrap();
            comp.start();
            doc.rebuild(&comp);
        }
        Ok(TRUE)
    }

    fn OnUpdateComposition(
        &self,
        _pcomposition: Ref<ITfCompositionView>,
        _prangenew: Ref<ITfRange>,
    ) -> Result<()> {
        self.invalidate();
        Ok(())
    }

    fn OnEndComposition(&self, _pcomposition: Ref<ITfCompositionView>) -> Result<()> {
        // end() は確定文字を pending（エコー待ちオーバーレイ）として保持するので、
        // 直後に GetText されても確定済み文字が見える。文書の内容は end() の前後で
        // 変わらないため、TSF への通知は不要（かつロック中なので送ってはいけない）。
        let output = {
            let mut doc = self.shared.doc.lock().unwrap();
            let mut comp = self.shared.composition.lock().unwrap();
            let output = comp.end();
            doc.rebuild(&comp);
            output
        };
        if !output.is_empty() {
            // TSF ロック中の直接 write_pty は ConPTY エコーのタイミング問題を起こすため、
            // PostMessage で遅延送信する。
            crate::window::post_deferred_pty_write(self.hwnd, output);
        }
        self.invalidate();
        Ok(())
    }
}

// --- ITextStoreACP ---

impl ITextStoreACP_Impl for TextStore_Impl {
    fn AdviseSink(&self, _riid: *const GUID, punk: Ref<IUnknown>, dwmask: u32) -> Result<()> {
        let sink: ITextStoreACPSink = punk.ok()?.cast()?;
        let mut shared = self.shared.sink.lock().unwrap();
        shared.sink = Some(sink);
        shared.mask = dwmask;
        Ok(())
    }

    fn UnadviseSink(&self, _punk: Ref<IUnknown>) -> Result<()> {
        let mut shared = self.shared.sink.lock().unwrap();
        shared.sink = None;
        shared.mask = 0;
        Ok(())
    }

    fn RequestLock(&self, dwlockflags: u32) -> Result<HRESULT> {
        let sink = { self.shared.sink.lock().unwrap().sink.clone() };
        let Some(sink) = sink else {
            return Err(E_FAIL.into());
        };

        let kind = match self.shared.lock.lock().unwrap().request(dwlockflags) {
            Ok(kind) => kind,
            // 付与できない場合の HRESULT は phrSession（= Ok の中身）に載せる。
            // メソッド自体は S_OK を返すのが TSF の契約。
            Err(hr) => return Ok(hr),
        };

        // OnLockGranted に渡せるのは TS_LF_READ / TS_LF_READWRITE のみ。
        // TS_LF_SYNC を混ぜると要求種別と一致せず E_UNEXPECTED になる。
        let first = unsafe { sink.OnLockGranted(TEXT_STORE_LOCK_FLAGS(kind)) };

        // 保留中の非同期要求を掃き出す。掃き出し中にさらに積まれることがあるのでループ。
        loop {
            let next = self.shared.lock.lock().unwrap().release();
            let Some(kind) = next else { break };
            let _ = unsafe { sink.OnLockGranted(TEXT_STORE_LOCK_FLAGS(kind)) };
        }

        match first {
            Ok(()) => Ok(S_OK),
            Err(e) => Ok(e.code()),
        }
    }

    fn GetStatus(&self) -> Result<TS_STATUS> {
        Ok(TS_STATUS {
            dwDynamicFlags: 0,
            // TS_SS_TRANSITORY は付けない。付けると CUAS の IMM32 互換パスに落ち、
            // IME がバッファ内容を読めなくなる（本プロジェクトの目的そのもの）。
            dwStaticFlags: TS_SS_NOHIDDENTEXT,
        })
    }

    fn QueryInsert(
        &self,
        acpteststart: i32,
        acptestend: i32,
        _cch: u32,
        pacpresultstart: *mut i32,
        pacpresultend: *mut i32,
    ) -> Result<()> {
        let len = acp_len(&self.shared.doc.lock().unwrap().text);
        let start = acpteststart.clamp(0, len);
        let end = acptestend.clamp(start, len);
        unsafe {
            if !pacpresultstart.is_null() {
                *pacpresultstart = start;
            }
            if !pacpresultend.is_null() {
                *pacpresultend = end;
            }
        }
        Ok(())
    }

    fn GetSelection(
        &self,
        _ulindex: u32,
        ulcount: u32,
        pselection: *mut TS_SELECTION_ACP,
        pcfetched: *mut u32,
    ) -> Result<()> {
        if !self.has_read_lock() {
            return Err(TS_E_NOLOCK.into());
        }
        unsafe {
            if !pcfetched.is_null() {
                *pcfetched = 0;
            }
        }
        if ulcount == 0 || pselection.is_null() {
            return Ok(());
        }
        let acp = self.shared.doc.lock().unwrap().sel as i32;
        unsafe {
            (*pselection).acpStart = acp;
            (*pselection).acpEnd = acp;
            (*pselection).style.ase = TS_AE_END;
            (*pselection).style.fInterimChar = false.into();
            if !pcfetched.is_null() {
                *pcfetched = 1;
            }
        }
        Ok(())
    }

    fn SetSelection(&self, _ulcount: u32, _pselection: *const TS_SELECTION_ACP) -> Result<()> {
        Ok(())
    }

    fn GetText(
        &self,
        acpstart: i32,
        acpend: i32,
        pchplain: PWSTR,
        cchplainreq: u32,
        pcchplainret: *mut u32,
        prgruninfo: *mut TS_RUNINFO,
        cruninforeq: u32,
        pcruninforet: *mut u32,
        pacpnext: *mut i32,
    ) -> Result<()> {
        if !self.has_read_lock() {
            return Err(TS_E_NOLOCK.into());
        }
        let doc = self.shared.doc.lock().unwrap();
        let len = acp_len(&doc.text);
        // acpend == -1 は「文書の終端まで」の意味
        let end = if acpend < 0 { len } else { acpend };
        if acpstart < 0 || acpstart > len || end > len || end < acpstart {
            return Err(TS_E_INVALIDPOS.into());
        }

        let (start, end) = (acpstart as usize, end as usize);
        let slice = &doc.text[start..end];
        let copy_len = slice.len().min(cchplainreq as usize);

        unsafe {
            if !pchplain.is_null() && copy_len > 0 {
                std::ptr::copy_nonoverlapping(slice.as_ptr(), pchplain.0, copy_len);
            }
            if !pcchplainret.is_null() {
                *pcchplainret = copy_len as u32;
            }
            let runs = if cruninforeq > 0 && !prgruninfo.is_null() {
                (*prgruninfo).uCount = copy_len as u32;
                (*prgruninfo).r#type = TS_RT_PLAIN;
                1
            } else {
                0
            };
            if !pcruninforet.is_null() {
                *pcruninforet = runs;
            }
            if !pacpnext.is_null() {
                *pacpnext = (start + copy_len) as i32;
            }
        }
        Ok(())
    }

    fn SetText(
        &self,
        _dwflags: u32,
        acpstart: i32,
        acpend: i32,
        pchtext: &PCWSTR,
        cch: u32,
    ) -> Result<TS_TEXTCHANGE> {
        if !self.has_write_lock() {
            return Err(TS_E_NOLOCK.into());
        }
        let text = read_wide(pchtext, cch);
        if !self.apply_ime_text(&text, acpstart, acpend) {
            // composition 外の入力はそのまま PTY へ送る
            let app = self.app.lock().unwrap();
            let _ = app.write_pty(text.as_bytes());
        }
        self.invalidate();

        Ok(TS_TEXTCHANGE {
            acpStart: acpstart,
            acpOldEnd: acpend,
            acpNewEnd: acpstart.saturating_add(cch as i32),
        })
    }

    fn GetFormattedText(
        &self,
        _acpstart: i32,
        _acpend: i32,
    ) -> Result<windows::Win32::System::Com::IDataObject> {
        Err(E_NOTIMPL.into())
    }

    fn GetEmbedded(
        &self,
        _acppos: i32,
        _rguidservice: *const GUID,
        _riid: *const GUID,
    ) -> Result<IUnknown> {
        Err(E_NOTIMPL.into())
    }

    fn QueryInsertEmbedded(
        &self,
        _pguidservice: *const GUID,
        _pformatetc: *const windows::Win32::System::Com::FORMATETC,
    ) -> Result<BOOL> {
        Ok(FALSE)
    }

    fn InsertEmbedded(
        &self,
        _dwflags: u32,
        _acpstart: i32,
        _acpend: i32,
        _pdataobject: Ref<windows::Win32::System::Com::IDataObject>,
    ) -> Result<TS_TEXTCHANGE> {
        Err(E_NOTIMPL.into())
    }

    fn InsertTextAtSelection(
        &self,
        dwflags: u32,
        pchtext: &PCWSTR,
        cch: u32,
        pacpstart: *mut i32,
        pacpend: *mut i32,
        pchange: *mut TS_TEXTCHANGE,
    ) -> Result<()> {
        let query_only = dwflags & TF_IAS_QUERYONLY.0 != 0;
        if query_only {
            if !self.has_read_lock() {
                return Err(TS_E_NOLOCK.into());
            }
        } else if !self.has_write_lock() {
            return Err(TS_E_NOLOCK.into());
        }

        // composition 中は preedit 末尾が挿入点
        let insert_acp = {
            let doc = self.shared.doc.lock().unwrap();
            let comp = self.shared.composition.lock().unwrap();
            let base = doc.preedit_base(&comp) + comp.preedit.encode_utf16().count();
            i32::try_from(base).unwrap_or(i32::MAX)
        };

        if query_only {
            unsafe {
                if !pacpstart.is_null() {
                    *pacpstart = insert_acp;
                }
                if !pacpend.is_null() {
                    *pacpend = insert_acp;
                }
            }
            return Ok(());
        }

        // composition 中は preedit 末尾への追加、そうでなければ PTY へ送信
        let text = read_wide(pchtext, cch);
        if !self.apply_ime_text(&text, insert_acp, insert_acp) {
            let app = self.app.lock().unwrap();
            let _ = app.write_pty(text.as_bytes());
        }
        self.invalidate();

        let new_end = insert_acp.saturating_add(cch as i32);
        unsafe {
            if !pacpstart.is_null() {
                *pacpstart = insert_acp;
            }
            if !pacpend.is_null() {
                *pacpend = new_end;
            }
            if !pchange.is_null() {
                (*pchange).acpStart = insert_acp;
                (*pchange).acpOldEnd = insert_acp;
                (*pchange).acpNewEnd = new_end;
            }
        }
        Ok(())
    }

    fn InsertEmbeddedAtSelection(
        &self,
        _dwflags: u32,
        _pdataobject: Ref<windows::Win32::System::Com::IDataObject>,
        _pacpstart: *mut i32,
        _pacpend: *mut i32,
        _pchange: *mut TS_TEXTCHANGE,
    ) -> Result<()> {
        Err(E_NOTIMPL.into())
    }

    fn RequestSupportedAttrs(
        &self,
        _dwflags: u32,
        _cfilterattrs: u32,
        _pafilterattrs: *const GUID,
    ) -> Result<()> {
        Ok(())
    }

    fn RequestAttrsAtPosition(
        &self,
        _acppos: i32,
        _cfilterattrs: u32,
        _pafilterattrs: *const GUID,
        _dwflags: u32,
    ) -> Result<()> {
        Ok(())
    }

    fn RequestAttrsTransitioningAtPosition(
        &self,
        _acppos: i32,
        _cfilterattrs: u32,
        _pafilterattrs: *const GUID,
        _dwflags: u32,
    ) -> Result<()> {
        Ok(())
    }

    fn FindNextAttrTransition(
        &self,
        _acpstart: i32,
        _acphalt: i32,
        _cfilterattrs: u32,
        _pafilterattrs: *const GUID,
        _dwflags: u32,
        pacpnext: *mut i32,
        pffound: *mut BOOL,
        _plfoundoffset: *mut i32,
    ) -> Result<()> {
        unsafe {
            if !pacpnext.is_null() {
                *pacpnext = 0;
            }
            if !pffound.is_null() {
                *pffound = FALSE;
            }
        }
        Ok(())
    }

    fn RetrieveRequestedAttrs(
        &self,
        _ulcount: u32,
        _paattrvals: *mut TS_ATTRVAL,
        pcfetched: *mut u32,
    ) -> Result<()> {
        unsafe {
            if !pcfetched.is_null() {
                *pcfetched = 0;
            }
        }
        Ok(())
    }

    fn GetEndACP(&self) -> Result<i32> {
        if !self.has_read_lock() {
            return Err(TS_E_NOLOCK.into());
        }
        Ok(acp_len(&self.shared.doc.lock().unwrap().text))
    }

    fn GetActiveView(&self) -> Result<u32> {
        Ok(1)
    }

    // 以降のレイアウト照会（GetACPFromPoint / GetTextExt / GetScreenExt）は
    // 画面座標を返すだけで文書の一貫性には関わらないため、ロック検査を行わない。
    // ここでエラー HRESULT を返すと IME 側が落ちる報告があるため、常に値を返す。

    fn GetACPFromPoint(
        &self,
        _vcview: u32,
        ptscreen: *const POINT,
        _dwflags: u32,
    ) -> Result<i32> {
        if ptscreen.is_null() {
            return Err(E_INVALIDARG.into());
        }
        let pt = unsafe { *ptscreen };
        let app = self.app.lock().unwrap();
        let (cell_w, cell_h) = app.cell_size();
        let (_, grid_y) = app.grid_origin();
        let mut client_pt = pt;
        unsafe {
            let _ = ScreenToClient(self.hwnd, &mut client_pt);
        }
        let col = (client_pt.x as f32 / cell_w).max(0.0) as usize;
        let row = ((client_pt.y as f32 - grid_y) / cell_h).max(0.0) as usize;
        let acp = app.active().term.grid_to_acp(row, col);
        Ok(acp as i32)
    }

    fn GetTextExt(
        &self,
        _vcview: u32,
        acpstart: i32,
        acpend: i32,
        prc: *mut RECT,
        pfclipped: *mut BOOL,
    ) -> Result<()> {
        if prc.is_null() {
            return Err(E_INVALIDARG.into());
        }
        let composing = self.shared.composition.lock().unwrap().composing;
        let app = self.app.lock().unwrap();
        let (cell_w, cell_h) = app.cell_size();
        let (_, grid_y) = app.grid_origin();
        let grid_y_i = grid_y as i32;

        let mut rect = if composing {
            // Composition 中: カーソル位置を直接使う（ACP→グリッド変換の誤差を回避）
            let (cursor_row, cursor_col) = app.active().term.cursor_pos();
            let preedit_cols = self.preedit_utf16_offset_to_cols(acpend - acpstart);
            let x = (cursor_col as f32 * cell_w) as i32;
            let y = (cursor_row as f32 * cell_h) as i32 + grid_y_i;
            let right = x + (preedit_cols as f32 * cell_w) as i32;
            RECT { left: x, top: y, right: right.max(x), bottom: y + cell_h as i32 }
        } else {
            let (start_row, start_col) = app.acp_to_grid(acpstart.max(0) as usize);
            if acpstart == acpend {
                let x = (start_col as f32 * cell_w) as i32;
                let y = (start_row as f32 * cell_h) as i32 + grid_y_i;
                RECT { left: x, top: y, right: x, bottom: y + cell_h as i32 }
            } else {
                let (end_row, end_col) = app.acp_to_grid(acpend.max(0) as usize);
                RECT {
                    left: (start_col as f32 * cell_w) as i32,
                    top: (start_row as f32 * cell_h) as i32 + grid_y_i,
                    right: (end_col as f32 * cell_w) as i32,
                    bottom: ((end_row + 1) as f32 * cell_h) as i32 + grid_y_i,
                }
            }
        };

        // クライアント座標 → スクリーン座標
        let mut top_left = POINT { x: rect.left, y: rect.top };
        let mut bottom_right = POINT { x: rect.right, y: rect.bottom };
        unsafe {
            let _ = ClientToScreen(self.hwnd, &mut top_left);
            let _ = ClientToScreen(self.hwnd, &mut bottom_right);
            rect.left = top_left.x;
            rect.top = top_left.y;
            rect.right = bottom_right.x;
            rect.bottom = bottom_right.y;
            *prc = rect;
            if !pfclipped.is_null() {
                *pfclipped = FALSE;
            }
        }
        Ok(())
    }

    fn GetScreenExt(&self, _vcview: u32) -> Result<RECT> {
        let mut rect = RECT::default();
        unsafe {
            let _ = GetClientRect(self.hwnd, &mut rect);
            let mut top_left = POINT { x: rect.left, y: rect.top };
            let mut bottom_right = POINT { x: rect.right, y: rect.bottom };
            let _ = ClientToScreen(self.hwnd, &mut top_left);
            let _ = ClientToScreen(self.hwnd, &mut bottom_right);
            rect.left = top_left.x;
            rect.top = top_left.y;
            rect.right = bottom_right.x;
            rect.bottom = bottom_right.y;
        }
        Ok(rect)
    }

    fn GetWnd(&self, _vcview: u32) -> Result<HWND> {
        Ok(self.hwnd)
    }
}

// --- TsfContext ---

/// AtomicBool を Drop で false に戻す再入ガード
struct ReentryGuard<'a>(&'a AtomicBool);

impl Drop for ReentryGuard<'_> {
    fn drop(&mut self) {
        self.0.store(false, Ordering::Release);
    }
}

/// TSF セットアップの戻り値
pub struct TsfContext {
    pub thread_mgr: ITfThreadMgr,
    pub doc_mgr: ITfDocumentMgr,
    pub keystroke_mgr: ITfKeystrokeMgr,
    shared: Arc<TsfShared>,
    app: Arc<Mutex<App>>,
    /// grid 読み出し用の使い回しバッファ（毎フレームのヒープ確保を避ける）
    scratch: Mutex<Vec<u16>>,
    /// 差分計算用に旧文書を退避するバッファ
    prev_text: Mutex<Vec<u16>>,
    /// notify_change 実行中フラグ（通知の中から TSF が同期的に呼び戻すため）
    notifying: AtomicBool,
    _composition_sink_cookie: u32,
}

// COM オブジェクトはメインスレッド (STA) でのみ使用するため安全
unsafe impl Send for TsfContext {}
unsafe impl Sync for TsfContext {}

impl TsfContext {
    /// Composition 中かどうか
    pub fn is_composing(&self) -> bool {
        self.shared.composition.lock().unwrap().composing
    }

    /// 現在の preedit テキスト
    pub fn preedit(&self) -> String {
        self.shared.composition.lock().unwrap().preedit.clone()
    }

    /// grid の内容をミラーへ取り込み、変化したぶんだけ TSF に通知する。
    ///
    /// **ミラーの grid 由来部分を更新する唯一の場所**。ロック外（フレームタイマー）から
    /// 呼ばれる。「ミラー更新 → 通知」の順を守ること: TSF はこの通知の中から
    /// `RequestLock` → `OnLockGranted` → `GetText` と同期的に呼び戻してくるため、
    /// 通知より先にミラーが新しい内容になっていなければ整合が取れない。
    pub fn notify_change(&self) {
        // 通知の中から呼び戻された場合は何もしない
        if self.notifying.swap(true, Ordering::AcqRel) {
            return;
        }
        let _guard = ReentryGuard(&self.notifying);

        // ロック保持中は文書を変えても通知してもいけない
        if self.shared.lock.lock().unwrap().current != 0 {
            return;
        }
        // composition 中は grid 由来部分を凍結する。
        // preedit の最中に ACP が動くと変換が壊れる（Chromium / Firefox も同じ）。
        if self.shared.composition.lock().unwrap().composing {
            return;
        }

        let (sink, mask) = {
            let shared = self.shared.sink.lock().unwrap();
            (shared.sink.clone(), shared.mask)
        };
        let Some(sink) = sink else { return };

        let (change, sel_changed) = {
            let mut scratch = self.scratch.lock().unwrap();
            let new_sel = {
                let app = self.app.lock().unwrap();
                app.screen_text_utf16(&mut scratch)
            };

            let mut doc = self.shared.doc.lock().unwrap();
            let mut comp = self.shared.composition.lock().unwrap();

            // 確定文字が grid にエコー済みならオーバーレイを解除する
            comp.reconcile_pending(&scratch[..new_sel.min(scratch.len())]);

            // 旧文書を退避（バッファは使い回す）してからミラーを更新
            let mut prev = self.prev_text.lock().unwrap();
            std::mem::swap(&mut *prev, &mut doc.text);
            let old_sel = doc.sel;

            // grid の内容を base に移す（毎フレームのコピーを避けバッファごと交換する。
            // scratch には旧 base が入るが、次回 screen_text_utf16 が clear する）
            std::mem::swap(&mut doc.base, &mut *scratch);
            doc.base_sel = new_sel;
            doc.rebuild(&comp);

            let change = if mask & TS_AS_TEXT_CHANGE != 0 && *prev != doc.text {
                let (start, old_end, new_end) = text_diff(prev.as_slice(), doc.text.as_slice());
                (start != old_end || start != new_end).then_some(TS_TEXTCHANGE {
                    acpStart: start,
                    acpOldEnd: old_end,
                    acpNewEnd: new_end,
                })
            } else {
                None
            };
            let sel_changed = mask & TS_AS_SEL_CHANGE != 0 && old_sel != doc.sel;
            (change, sel_changed)
        };

        // ここまでで全てのロックを手放していること（通知の中で TSF が呼び戻してくる）
        if let Some(change) = change {
            unsafe {
                let _ = sink.OnTextChange(TS_ST_NONE, &change);
            }
        }
        if sel_changed {
            unsafe {
                let _ = sink.OnSelectionChange();
            }
        }
    }

    /// テキスト/カーソルの画面座標が変わったとき（スクロール・リサイズ・移動）に
    /// レイアウト変更を通知し、IME に GetTextExt を再取得させ候補位置を追従させる。
    pub fn notify_layout_change(&self) {
        // ロック中に sink を呼んではいけない
        if self.shared.lock.lock().unwrap().current != 0 {
            return;
        }
        let (sink, mask) = {
            let shared = self.shared.sink.lock().unwrap();
            (shared.sink.clone(), shared.mask)
        };
        if let Some(sink) = sink
            && mask & TS_AS_LAYOUT_CHANGE != 0
        {
            unsafe {
                let _ = sink.OnLayoutChange(TS_LC_CHANGE, 1);
            }
        }
    }
}

/// TSF をセットアップして TextStore を登録
pub fn setup_tsf(app: Arc<Mutex<App>>, hwnd: HWND) -> Result<TsfContext> {
    let thread_mgr: ITfThreadMgr = unsafe {
        windows::Win32::System::Com::CoCreateInstance(
            &CLSID_TF_ThreadMgr,
            None,
            windows::Win32::System::Com::CLSCTX_INPROC_SERVER,
        )?
    };

    let client_id = unsafe { thread_mgr.Activate()? };

    let doc_mgr = unsafe { thread_mgr.CreateDocumentMgr()? };

    #[allow(clippy::arc_with_non_send_sync)] // COM オブジェクトは Send/Sync ではないが Mutex で保護
    let shared = Arc::new(TsfShared::new());
    let text_store = TextStore::new(Arc::clone(&app), hwnd, Arc::clone(&shared));
    let text_store_unk: IUnknown = text_store.into();

    let mut context: Option<ITfContext> = None;
    let mut edit_cookie = 0u32;
    let mut composition_sink_cookie = 0u32;
    unsafe {
        doc_mgr.CreateContext(client_id, 0, &text_store_unk, &mut context, &mut edit_cookie)?;

        if let Some(ref ctx) = context {
            let source: ITfSource = ctx.cast()?;
            // CONNECT_E_ADVISELIMIT: CreateContext 時に TSF が TextStore の
            // ITfContextOwnerCompositionSink を自動登録済みの場合があるため、
            // エラーは無視する。
            if let Ok(cookie) =
                source.AdviseSink(&ITfContextOwnerCompositionSink::IID, &text_store_unk)
            {
                composition_sink_cookie = cookie;
            }

            doc_mgr.Push(ctx)?;
        }
        thread_mgr.SetFocus(&doc_mgr)?;
    }

    // ウィンドウにドキュメントマネージャを関連付け。
    // WM_SETFOCUS 時に TSF が自動的に SetFocus を呼び出し、
    // IME (rtry 等) が ITextStoreACP にアクセスできるようにする。
    let _ = unsafe { thread_mgr.AssociateFocus(hwnd, &doc_mgr) };

    // ITfKeystrokeMgr を取得。メッセージループで TSF にキーをルーティングするために必要。
    // これがないと CUAS が IMM32 互換パスにフォールバックし、MS IME の composition が
    // ITextStoreACP 経由ではなく WM_IME_COMPOSITION 経由になる。
    let keystroke_mgr: ITfKeystrokeMgr = thread_mgr.cast()?;

    Ok(TsfContext {
        thread_mgr,
        doc_mgr,
        keystroke_mgr,
        shared,
        app,
        scratch: Mutex::new(Vec::new()),
        prev_text: Mutex::new(Vec::new()),
        notifying: AtomicBool::new(false),
        _composition_sink_cookie: composition_sink_cookie,
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::term::TermWrapper;

    const BS: u8 = 0x7f;

    fn utf16(s: &str) -> Vec<u16> {
        s.encode_utf16().collect()
    }

    /// base とカーソル ACP からミラーを組み立て、(文字列, カーソル) を返す
    fn mirror_of(base: &str, base_sel: usize, comp: &CompositionState) -> (String, usize) {
        let mut doc = MirrorDoc {
            base: utf16(base),
            base_sel,
            ..Default::default()
        };
        doc.rebuild(comp);
        (String::from_utf16_lossy(&doc.text), doc.sel)
    }

    // --- ドキュメントロック（TSF 契約）---

    #[test]
    fn test_非ロック時のロック要求は付与されsyncビットが落ちる() {
        let mut lock = LockState::default();
        // TS_LF_READ | TS_LF_SYNC で要求 → OnLockGranted には TS_LF_READ だけ渡す
        // （TS_LF_SYNC を混ぜると E_UNEXPECTED で fail-fast する）
        assert_eq!(lock.request(TS_LF_READ.0 | TS_LF_SYNC), Ok(TS_LF_READ.0));
        assert_eq!(lock.current, TS_LF_READ.0);
        assert_eq!(
            LockState::default().request(TS_LF_READWRITE.0 | TS_LF_SYNC),
            Ok(TS_LF_READWRITE.0)
        );
    }

    #[test]
    fn test_ロック中の同期要求はts_e_synchronousで拒否される() {
        let mut lock = LockState::default();
        lock.request(TS_LF_READ.0).unwrap();
        assert_eq!(
            lock.request(TS_LF_READWRITE.0 | TS_LF_SYNC),
            Err(TS_E_SYNCHRONOUS)
        );
        // キューには積まれない
        assert!(lock.queued.is_empty());
    }

    #[test]
    fn test_ロック中の非同期要求はキューされts_s_asyncを返す() {
        let mut lock = LockState::default();
        lock.request(TS_LF_READ.0).unwrap();
        assert_eq!(lock.request(TS_LF_READWRITE.0), Err(TS_S_ASYNC));
        assert_eq!(lock.request(TS_LF_READ.0), Err(TS_S_ASYNC));
        // 解放するとキューの順に付与され、空になったら None
        assert_eq!(lock.release(), Some(TS_LF_READWRITE.0));
        assert_eq!(lock.current, TS_LF_READWRITE.0);
        assert_eq!(lock.release(), Some(TS_LF_READ.0));
        assert_eq!(lock.release(), None);
        assert_eq!(lock.current, 0);
    }

    #[test]
    fn test_ロック種別の判定() {
        let mut lock = LockState::default();
        assert!(!lock.has_read() && !lock.has_write());
        lock.request(TS_LF_READ.0).unwrap();
        assert!(lock.has_read() && !lock.has_write());
        lock.release();
        lock.request(TS_LF_READWRITE.0).unwrap();
        assert!(lock.has_read() && lock.has_write());
    }

    // --- ミラー文書の組み立て ---

    #[test]
    fn test_オーバーレイが無ければミラーはbaseそのもの() {
        let comp = CompositionState::new();
        assert_eq!(mirror_of("ab", 2, &comp), ("ab".into(), 2));
        assert_eq!(mirror_of("ab", 1, &comp), ("ab".into(), 1));
    }

    #[test]
    fn test_確定pendingは挿入でなく置換で重なる() {
        // 「ねこ猫」バグ再発防止: grid "ねこ" に pending(erase=2,"猫") → "猫"
        let mut comp = CompositionState::new();
        comp.pending_erase = 2;
        comp.pending_text = "猫".into();
        assert_eq!(mirror_of("ねこ", 2, &comp), ("猫".into(), 1));
    }

    #[test]
    fn test_preeditは確定pendingの上に乗る() {
        // 連続入力: grid 空 + pending "ね"(エコー前) + preedit "こ" → "ねこ"
        let mut comp = CompositionState::new();
        comp.pending_text = "ね".into();
        comp.composing = true;
        comp.preedit = "こ".into();
        assert_eq!(mirror_of("", 0, &comp), ("ねこ".into(), 2));
    }

    #[test]
    fn test_カーソル後ろのテキストは保たれる() {
        let mut comp = CompositionState::new();
        comp.composing = true;
        comp.preedit = "X".into();
        // "ab|cd" の位置に preedit "X" → "abXcd"、カーソルは X の直後
        assert_eq!(mirror_of("abcd", 2, &comp), ("abXcd".into(), 3));
    }

    // --- composition 終了で文書が変わらないこと（今回の fail-fast の再発防止）---

    #[test]
    fn test_composition終了前後でtsfに見せる文書が変わらない() {
        // エコー前に「ね」を確定 → 続けて「こ」を composition
        let mut comp = CompositionState::new();
        comp.pending_text = "ね".into();
        comp.start();
        comp.set_text("こ", 1, 1, 1);
        let before = mirror_of("", 0, &comp);
        assert_eq!(before, ("ねこ".into(), 2));

        // 確定しても TSF から見える文書は同じでなければならない。
        // （変わると「通知していない文書変化」になり TSF が fail-fast する）
        let out = comp.end();
        assert_eq!(mirror_of("", 0, &comp), before, "確定前後で文書が変化した");
        assert_eq!(out, "こ".as_bytes());
    }

    #[test]
    fn test_置換確定でも文書が変わらない() {
        // pending "ねこ"（エコー前）を「猫」に変換確定
        let mut comp = CompositionState::new();
        comp.pending_text = "ねこ".into();
        comp.start();
        comp.set_text("猫", 0, 2, 2);
        let before = mirror_of("", 0, &comp);
        assert_eq!(before, ("猫".into(), 1));

        let out = comp.end();
        assert_eq!(mirror_of("", 0, &comp), before, "確定前後で文書が変化した");
        let mut expected = vec![BS, BS];
        expected.extend("猫".as_bytes());
        assert_eq!(out, expected);
    }

    #[test]
    fn test_pendingを超える消去はgrid側にも及ぶ() {
        // grid に "ね"、pending に "こ"（エコー前）。この 2 文字を「猫」に置換確定すると
        // pending 1 文字ぶんでは足りず、grid 側の 1 文字も消す必要がある。
        let mut comp = CompositionState::new();
        comp.pending_text = "こ".into();
        comp.start();
        comp.set_text("猫", 0, 2, 2);
        let before = mirror_of("ね", 1, &comp);
        assert_eq!(before, ("猫".into(), 1));

        comp.end();
        assert_eq!(comp.pending_erase, 1, "grid 側の 1 文字を消す指示が残るべき");
        assert_eq!(comp.pending_text, "猫");
        assert_eq!(mirror_of("ね", 1, &comp), before);
    }

    // --- Composition: rtry パターン（1文字ずつ独立した composition）---

    #[test]
    fn test_rtry風変換でバックスペースと漢字が送られる() {
        let mut comp = CompositionState::new();

        // "ね" 入力（base=0, 挿入: acp=0..0）
        comp.start();
        comp.set_text("ね", 0, 0, 0);
        assert_eq!(comp.end(), "ね".as_bytes());

        // "こ" 入力（pending "ね" のぶんカーソルが 1 進む）
        comp.start();
        comp.set_text("こ", 1, 1, 1);
        assert_eq!(comp.end(), "こ".as_bytes());

        // "ねこ" → "猫" 変換（base より前を指す → BS×2）
        comp.start();
        comp.set_text("猫", 0, 2, 2);
        let mut expected = vec![BS, BS];
        expected.extend("猫".as_bytes());
        assert_eq!(comp.end(), expected);
    }

    #[test]
    fn test_変換なしの連続入力でバックスペースが送られない() {
        let mut comp = CompositionState::new();

        comp.start();
        comp.set_text("ね", 0, 0, 0);
        let out1 = comp.end();
        comp.start();
        comp.set_text("こ", 1, 1, 1);
        let out2 = comp.end();

        assert_eq!(out1, "ね".as_bytes());
        assert_eq!(out2, "こ".as_bytes());
        assert!(!out1.contains(&BS));
        assert!(!out2.contains(&BS));
    }

    #[test]
    fn test_preeditが空なら何も送信しない() {
        let mut comp = CompositionState::new();
        comp.start();
        assert!(comp.end().is_empty());
    }

    // --- Composition: MS IME パターン（1 composition 内で逐次挿入）---

    #[test]
    fn test_ms_ime風の逐次挿入でpreeditが蓄積される() {
        let mut comp = CompositionState::new();
        comp.start();
        comp.set_text("あ", 0, 0, 0);
        assert_eq!(comp.preedit, "あ");
        comp.set_text("い", 1, 1, 0);
        assert_eq!(comp.preedit, "あい");
        comp.set_text("う", 2, 2, 0);
        assert_eq!(comp.preedit, "あいう");
        assert_eq!(comp.end(), "あいう".as_bytes());
    }

    #[test]
    fn test_ms_ime風の変換はpreedit内置換なのでバックスペースなし() {
        let mut comp = CompositionState::new();
        comp.start();
        comp.set_text("あ", 0, 0, 0);
        comp.set_text("い", 1, 1, 0);
        comp.set_text("う", 2, 2, 0);
        // 変換: preedit 内で "あいう" → "合い"（acp=0..3, base=0 → preedit 内置換）
        comp.set_text("合い", 0, 3, 0);
        assert_eq!(comp.preedit, "合い");
        assert_eq!(comp.end(), "合い".as_bytes());
    }

    #[test]
    fn test_reconcile_pendingはエコー検出で解除する() {
        let mut comp = CompositionState::new();
        comp.pending_text = "ね".into();
        // grid のカーソル前にまだ確定文字が無い → 維持
        comp.reconcile_pending(&utf16("> "));
        assert_eq!(comp.pending_text, "ね", "エコー前は維持");
        // grid のカーソル前に "ね" が現れた → 解除
        comp.reconcile_pending(&utf16("> ね"));
        assert_eq!(comp.pending_text, "", "エコー後は解除");
        assert_eq!(comp.pending_erase, 0);
    }

    // --- 差分算出 ---

    #[test]
    fn test_text_diffは最小レンジを返す() {
        assert_eq!(text_diff(&utf16("text"), &utf16("Text")), (0, 1, 1)); // 先頭 t→T 置換
        assert_eq!(text_diff(&utf16("text"), &utf16("tex")), (3, 4, 3)); // 末尾 t 削除
        assert_eq!(text_diff(&utf16("text"), &utf16("teaxt")), (2, 2, 3)); // e,x 間に a 挿入
        assert_eq!(text_diff(&utf16("abc"), &utf16("abc")), (3, 3, 3)); // 変化なし
    }

    // --- グリッド → ACP（UTF-16 単位）---

    #[test]
    fn test_screen_textが日本語テキストを含む() {
        let mut term = TermWrapper::new(80, 24);
        term.process("echo 漢字\r\n".as_bytes());
        let mut buf = Vec::new();
        term.screen_text_utf16(&mut buf);
        let text = String::from_utf16_lossy(&buf);
        assert!(text.contains("漢字"), "screen_text に '漢字' が含まれるべき");
    }

    #[test]
    fn test_screen_textがwide_char_spacerをスキップする() {
        let mut term = TermWrapper::new(80, 24);
        term.process("日本\r\n".as_bytes());
        let mut buf = Vec::new();
        term.screen_text_utf16(&mut buf);
        let text = String::from_utf16_lossy(&buf);
        assert!(text.starts_with("日本"), "先頭が '日本' であるべき: {text:?}");
    }

    #[test]
    fn test_カーソルacpはutf16コードユニット単位() {
        // 非 BMP 文字（サロゲートペア）があると、セル数(char 数)で数えた ACP は
        // GetText / GetEndACP が返す UTF-16 単位とずれる。
        let mut term = TermWrapper::new(4, 2);
        term.process("🎉\r\n".as_bytes());
        let mut buf = Vec::new();
        let acp = term.screen_text_utf16(&mut buf);
        let text = String::from_utf16_lossy(&buf);
        let first_line = text.split('\n').next().unwrap();

        // カーソルは 2 行目の先頭 → 1 行目の UTF-16 長 + '\n'
        assert_eq!(acp, first_line.encode_utf16().count() + 1, "text={text:?}");
        // char 数で数えた値とは一致しない（サロゲートペアのぶんずれる）
        assert_ne!(acp, first_line.chars().count() + 1, "UTF-16 単位になっていない");
        assert_eq!(buf.len(), text.encode_utf16().count());
    }

    #[test]
    fn test_grid_to_acpとacp_to_gridが往復する() {
        let mut term = TermWrapper::new(8, 3);
        term.process("あiu\r\nxyz\r\n".as_bytes());
        // 全角 'あ' の次の文字（列 2）の ACP は 1（'あ' は UTF-16 で 1 ユニット）
        assert_eq!(term.grid_to_acp(0, 2), 1);
        assert_eq!(term.acp_to_grid(1), (0, 2));
        // 2 行目の先頭: 1 行目の UTF-16 長 + '\n'
        let acp = term.grid_to_acp(1, 0);
        assert_eq!(term.acp_to_grid(acp), (1, 0));
    }
}
