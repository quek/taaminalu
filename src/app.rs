use std::io;
use std::time::Instant;

use windows::Win32::Foundation::HWND;
use windows::Win32::UI::WindowsAndMessaging::GetClientRect;

use crate::pty::ShellType;
use crate::render::Renderer;
use crate::tab::{Tab, TabId};
use crate::window::{encode_mouse_report, MouseEventKind, MouseReport};

/// 選択モード
#[derive(Clone, Copy, PartialEq)]
pub enum SelectionMode {
    /// 通常のドラッグ選択
    Normal,
    /// ダブルクリックによる単語単位選択
    Word,
}

/// マウスドラッグによるテキスト選択状態
///
/// 行座標は stable_row（スクロールバック先頭を 0 とする絶対行番号）で保持する。
/// stable_row = viewport_row + history_size - display_offset
/// これにより、ホイールスクロール（display_offset 変化）と出力スクロール
/// （history_size 増加）の両方で選択がコンテンツに追従する。
pub struct Selection {
    /// 選択開始位置 (stable_row, col) 0-indexed
    pub start: (usize, usize),
    /// 選択終了位置 (stable_row, col) 0-indexed
    pub end: (usize, usize),
    /// ドラッグ中か
    pub active: bool,
    /// 選択モード
    pub mode: SelectionMode,
    /// Word モードの起点単語範囲 ((stable_row, start_col), (stable_row, end_col))
    pub origin_word: Option<((usize, usize), (usize, usize))>,
}

impl Selection {
    /// 正規化: start が end より前になるよう並べ替え
    pub fn ordered(&self) -> ((usize, usize), (usize, usize)) {
        if self.start.0 < self.end.0
            || (self.start.0 == self.end.0 && self.start.1 <= self.end.1)
        {
            (self.start, self.end)
        } else {
            (self.end, self.start)
        }
    }

    /// ビューポート座標 (viewport_row, col) が選択範囲内か判定する。
    /// history_size と display_offset からビューポート行を stable_row に変換して比較。
    pub fn viewport_contains(&self, viewport_row: usize, col: usize, history_size: usize, display_offset: usize) -> bool {
        let stable_row = viewport_row + history_size - display_offset;
        self.contains(stable_row, col)
    }

    /// セル (row, col) が選択範囲内か（stable_row 座標）
    pub fn contains(&self, row: usize, col: usize) -> bool {
        let ((sr, sc), (er, ec)) = self.ordered();
        if row < sr || row > er {
            return false;
        }
        if sr == er {
            col >= sc && col <= ec
        } else if row == sr {
            col >= sc
        } else if row == er {
            col <= ec
        } else {
            true
        }
    }
}

/// マウスレポートで押下を報告済みのボタン。
///
/// 押下を報告したボタンの離上は、Shift・タブバー上・ウィンドウ外でも必ず同じタブへ報告する
/// （WezTerm/WT と同じ。離上が欠けるとアプリ側に押下中状態が残る）。
/// ボタン番号は 0=左, 1=中, 2=右。
#[derive(Default)]
pub struct ReportedButtons {
    /// bit0=左, bit1=中, bit2=右
    mask: u8,
    /// 押下を報告したタブ
    tab: Option<TabId>,
    /// 最後に報告したセル (row, col)。離上を合成するときの座標に使う。
    last_cell: (usize, usize),
}

impl ReportedButtons {
    /// 押下を報告したことを記録する
    pub fn press(&mut self, button: u8, tab: TabId, cell: (usize, usize)) {
        self.mask |= Self::bit(button);
        self.tab = Some(tab);
        self.last_cell = cell;
    }

    /// 押下中のモーション報告でセルを更新する
    pub fn moved(&mut self, cell: (usize, usize)) {
        self.last_cell = cell;
    }

    /// 離上。押下を報告済みならそのタブを返し、記録から外す。未報告なら None。
    pub fn release(&mut self, button: u8) -> Option<TabId> {
        let bit = Self::bit(button);
        if self.mask & bit == 0 {
            return None;
        }
        self.mask &= !bit;
        let tab = self.tab;
        if self.mask == 0 {
            self.tab = None;
        }
        tab
    }

    /// 押下中のボタン（ドラッグ中）。報告先タブと、モーションに使うボタン（左 > 中 > 右）。
    pub fn held(&self) -> Option<(TabId, u8)> {
        let button = (0..3u8).find(|&b| self.mask & Self::bit(b) != 0)?;
        Some((self.tab?, button))
    }

    /// 全ボタンを取り出してクリアする（キャプチャ・フォーカス喪失時の離上合成用）。
    /// 戻り値: (タブ, ボタンのビットマスク, 最後のセル)
    pub fn take_all(&mut self) -> Option<(TabId, u8, (usize, usize))> {
        let mask = std::mem::take(&mut self.mask);
        let tab = self.tab.take()?;
        (mask != 0).then_some((tab, mask, self.last_cell))
    }

    pub fn is_empty(&self) -> bool {
        self.mask == 0
    }

    fn bit(button: u8) -> u8 {
        1u8.checked_shl(u32::from(button)).unwrap_or(0)
    }
}

/// アプリケーション全体の状態
pub struct App {
    pub tabs: Vec<Tab>,
    pub active_tab: usize,
    pub renderer: Option<Renderer>,
    pub selection: Option<Selection>,
    /// マウスボタン押下位置（ピクセル座標 + グリッド座標、ドラッグ開始判定用）
    pub drag_origin: Option<(i16, i16, usize, usize)>,
    /// 直前のクリック情報（ダブルクリック検出用: 時刻, row, col）
    pub last_click: Option<(Instant, usize, usize)>,
    /// マウスレポートで直前に報告したセル (row, col)。
    /// モーション報告の間引き（同一セル内移動は送らない）に使う。ボタン離上で None にクリア。
    pub last_report_cell: Option<(usize, usize)>,
    /// マウスレポートで押下を報告済みのボタン（離上を必ず対にする）
    pub reported: ReportedButtons,
    /// ウィンドウがキーボードフォーカスを持っているか（WM_SETFOCUS/WM_KILLFOCUS）
    pub window_focused: bool,
    /// 最後にフォーカスイン（ESC [ I）を通知したタブ。None = どのタブもフォーカスなし
    focused_tab: Option<TabId>,
    /// アクティブタブに未描画の更新があるか。
    /// PTY リーダーがパース用ロック内で立て、UI スレッドの 16ms フレームタイマーが
    /// check-and-clear して再描画する（出力を 60fps に合体）。
    pub dirty: bool,
}

impl App {
    pub fn new(cols: usize, rows: usize) -> io::Result<Self> {
        let tab = Tab::new(cols, rows, ShellType::Cmd)?;
        Ok(Self {
            tabs: vec![tab],
            active_tab: 0,
            renderer: None,
            selection: None,
            drag_origin: None,
            last_click: None,
            last_report_cell: None,
            reported: ReportedButtons::default(),
            window_focused: false,
            focused_tab: None,
            dirty: false,
        })
    }

    /// Renderer を初期化し、グリッドサイズを再計算して全タブをリサイズ
    pub fn init_renderer(&mut self, hwnd: HWND) {
        let mut rect = windows::Win32::Foundation::RECT::default();
        unsafe { let _ = GetClientRect(hwnd, &mut rect); }
        let width = (rect.right - rect.left).max(1) as u32;
        let height = (rect.bottom - rect.top).max(1) as u32;

        match Renderer::new(hwnd, width, height) {
            Ok(renderer) => {
                let (cols, rows) = renderer.calc_grid_size(width, height);
                self.renderer = Some(renderer);
                if cols > 0 && rows > 0 {
                    for tab in &mut self.tabs {
                        tab.resize(cols, rows);
                    }
                }
            }
            Err(e) => eprintln!("Renderer init failed: {}", e),
        }
    }

    pub fn active(&self) -> &Tab {
        &self.tabs[self.active_tab]
    }

    pub fn paint(&self, hwnd: HWND, preedit: &str) {
        if let Some(ref renderer) = self.renderer {
            let tab_infos: Vec<(&str, TabId)> = self.tabs.iter()
                .map(|t| (t.title.as_str(), t.id))
                .collect();
            renderer.paint_with_tabs(hwnd, &self.active().term, &tab_infos, self.active_tab, preedit, self.selection.as_ref());
        }
    }

    pub fn on_resize(&mut self, width: u32, height: u32) {
        if let Some(ref renderer) = self.renderer {
            renderer.resize(width, height);
            let (cols, rows) = renderer.calc_grid_size(width, height);
            if cols > 0 && rows > 0 {
                for tab in &mut self.tabs {
                    tab.resize(cols, rows);
                }
            }
        }
    }

    /// PTY 出力をパースする。端末応答が新たに溜まり、UI スレッドでの書き戻しが必要になったら true。
    /// （PTY 読み取りスレッドから呼ばれるため、ここでは PTY に書かない。読み書きを別スレッドに保つ）
    pub fn process_pty_output_for_tab(&mut self, tab_id: TabId, data: &[u8]) -> bool {
        let cell_px = self.cell_size_px();
        let mut needs_flush = false;
        if let Some(tab) = self.tabs.iter_mut().find(|t| t.id == tab_id) {
            needs_flush = tab.process_pty_output(data, cell_px);
        }
        // アクティブタブの出力なら再描画フラグを立てる（背景タブは描画しない＝既存挙動）
        if self.active_tab_id() == tab_id {
            self.dirty = true;
        }
        needs_flush
    }

    /// 溜まった端末応答を PTY に書き戻す（UI スレッドから呼ぶ）
    pub fn flush_replies(&mut self, tab_id: TabId) -> io::Result<()> {
        match self.tabs.iter_mut().find(|t| t.id == tab_id) {
            Some(tab) => tab.flush_replies(),
            None => Ok(()), // 応答の書き戻し前にタブが閉じられた
        }
    }

    /// セルのピクセル寸法（CSI 14 t の応答用）
    fn cell_size_px(&self) -> (u16, u16) {
        let (w, h) = self.cell_size();
        (w.round() as u16, h.round() as u16)
    }

    // --- マウスレポート・フォーカス報告 ---

    /// 指定タブへマウスレポートを 1 件送る。
    /// タブが閉じられた・マウスモードが解除された場合は送らない（シェルに生のバイトが入るため）。
    /// 同一セル内のモーションは送らない（dedup）。
    pub fn report_mouse(&mut self, tab_id: TabId, rep: &MouseReport) -> io::Result<()> {
        let cell = (rep.row0, rep.col0);
        if rep.kind == MouseEventKind::Motion && self.last_report_cell == Some(cell) {
            return Ok(());
        }
        let Some(tab) = self.tabs.iter().find(|t| t.id == tab_id) else {
            return Ok(());
        };
        if !tab.term.is_mouse_reporting() {
            return Ok(());
        }
        if let Some(bytes) = encode_mouse_report(rep, tab.term.is_sgr_mouse()) {
            tab.write_pty(&bytes)?;
        }
        self.last_report_cell = Some(cell);
        Ok(())
    }

    /// 押下を報告済みの全ボタンの離上を合成して送る（キャプチャ喪失・フォーカス喪失・タブ切替時。
    /// WezTerm と同じく、アプリ側に押下中状態が残らないようにする）
    pub fn release_reported_buttons(&mut self) -> io::Result<()> {
        let Some((tab_id, mask, (row0, col0))) = self.reported.take_all() else {
            return Ok(());
        };
        let mut result = Ok(());
        for button in (0..3u8).filter(|b| mask & (1 << b) != 0) {
            // 合成した離上の修飾ビットは 0（実際のキー状態とは無関係なため）
            let rep = MouseReport { button, mods: 0, col0, row0, kind: MouseEventKind::Release };
            result = result.and(self.report_mouse(tab_id, &rep));
        }
        self.last_report_cell = None;
        result
    }

    /// フォーカス報告（ESC [ I / ESC [ O）を「ウィンドウのフォーカス × アクティブタブ」に合わせる。
    /// ウィンドウのフォーカス変化・タブ切替・タブ追加/削除の後に呼ぶ。
    /// フォーカスを失うタブには、押下中ボタンの離上を先に送る。
    pub fn sync_focus(&mut self) -> io::Result<()> {
        let desired = self.window_focused.then(|| self.active_tab_id());
        if desired == self.focused_tab {
            return Ok(());
        }
        let mut result = Ok(());
        if let Some(old) = self.focused_tab {
            result = result.and(self.release_reported_buttons());
            result = result.and(self.write_focus_report(old, false));
        }
        if let Some(new) = desired {
            result = result.and(self.write_focus_report(new, true));
        }
        self.focused_tab = desired;
        result
    }

    fn write_focus_report(&self, tab_id: TabId, focused: bool) -> io::Result<()> {
        let Some(tab) = self.tabs.iter().find(|t| t.id == tab_id) else {
            return Ok(()); // 閉じられたタブ
        };
        match tab.term.focus_report(focused) {
            Some(seq) => tab.write_pty(seq).map(|_| ()),
            None => Ok(()),
        }
    }

    // --- アクティブタブへの委譲 ---

    pub fn scroll_to_bottom(&mut self) {
        self.tabs[self.active_tab].term.scroll_to_bottom();
    }

    pub fn write_pty(&self, data: &[u8]) -> io::Result<usize> {
        self.active().write_pty(data)
    }

    /// TSF に見せる文書（UTF-16）を `out` に書き出し、カーソル ACP を返す。
    pub fn screen_text_utf16(&self, out: &mut Vec<u16>) -> usize {
        self.active().term.screen_text_utf16(out)
    }

    pub fn acp_to_grid(&self, acp: usize) -> (usize, usize) {
        self.active().term.acp_to_grid(acp)
    }

    pub fn cell_size(&self) -> (f32, f32) {
        self.renderer.as_ref()
            .map(|r| (r.cell_width, r.cell_height))
            .unwrap_or((8.0, 16.0))
    }

    pub fn grid_origin(&self) -> (f32, f32) {
        self.renderer.as_ref()
            .map(|r| (0.0, r.tab_bar_height()))
            .unwrap_or((0.0, 30.0))
    }

    // --- タブ管理 ---

    pub fn add_tab(&mut self, shell: ShellType, cols: usize, rows: usize) -> io::Result<TabId> {
        let tab = Tab::new(cols, rows, shell)?;
        let id = tab.id;
        self.tabs.push(tab);
        self.active_tab = self.tabs.len() - 1;
        self.sync_focus_after_tab_change();
        Ok(id)
    }

    /// タブを閉じる。最後のタブだった場合は true を返す
    pub fn close_tab(&mut self, index: usize) -> bool {
        if index >= self.tabs.len() {
            return false;
        }
        self.tabs.remove(index);
        if self.tabs.is_empty() {
            return true;
        }
        if self.active_tab >= self.tabs.len() {
            self.active_tab = self.tabs.len() - 1;
        }
        self.sync_focus_after_tab_change();
        false
    }

    pub fn switch_tab(&mut self, index: usize) {
        if index < self.tabs.len() {
            self.active_tab = index;
            self.sync_focus_after_tab_change();
        }
    }

    /// タブ構成の変更後にフォーカス報告を同期する。
    /// 書き込み失敗は PTY の終了を意味し、PTY 読み取りスレッドが EOF を検出して
    /// WM_TAB_CLOSED でタブを閉じるため、ここでは追加の処理をしない。
    fn sync_focus_after_tab_change(&mut self) {
        let _ = self.sync_focus();
    }

    pub fn find_tab_index(&self, id: TabId) -> Option<usize> {
        self.tabs.iter().position(|t| t.id == id)
    }

    pub fn tab_count(&self) -> usize {
        self.tabs.len()
    }

    pub fn active_tab_id(&self) -> TabId {
        self.active().id
    }

    /// 画面座標からグリッド座標に変換
    pub fn screen_to_grid(&self, x: f32, y: f32) -> (usize, usize) {
        let (cell_w, cell_h) = self.cell_size();
        let (_, grid_y) = self.grid_origin();
        let (cols, rows) = self.grid_size();
        let row = ((y - grid_y) / cell_h).max(0.0) as usize;
        let col = (x / cell_w).max(0.0) as usize;
        (row.min(rows.saturating_sub(1)), col.min(cols.saturating_sub(1)))
    }

    pub fn grid_size(&self) -> (usize, usize) {
        self.renderer.as_ref()
            .map(|r| r.current_grid_size())
            .unwrap_or((80, 24))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn make_selection(start: (usize, usize), end: (usize, usize)) -> Selection {
        Selection {
            start,
            end,
            active: false,
            mode: SelectionMode::Normal,
            origin_word: None,
        }
    }

    // --- ReportedButtons（マウスレポートの押下・離上の対応付け）---

    #[test]
    fn test_報告した押下の離上は報告先タブへ返る() {
        let mut b = ReportedButtons::default();
        b.press(0, 7, (3, 4));
        assert_eq!(b.held(), Some((7, 0)), "ドラッグ中");
        assert_eq!(b.release(0), Some(7), "離上は押下を報告したタブへ");
        assert!(b.is_empty(), "離上後は空");
        assert_eq!(b.release(0), None, "二重の離上は報告しない");
    }

    #[test]
    fn test_押下を報告していないボタンの離上は報告しない() {
        // Shift 押下でローカル選択になった押下などは報告対象外
        let mut b = ReportedButtons::default();
        assert_eq!(b.release(0), None);
        b.press(0, 1, (0, 0));
        assert_eq!(b.release(2), None, "右は押下を報告していない");
        assert_eq!(b.held(), Some((1, 0)), "左はまだ押下中");
    }

    #[test]
    fn test_複数ボタン押下中のモーションは左_中_右の優先で選ぶ() {
        let cases: [(&[u8], u8); 4] = [
            (&[2], 2),
            (&[1, 2], 1),
            (&[2, 0], 0),
            (&[0, 1, 2], 0),
        ];
        for (pressed, expected) in cases {
            let mut b = ReportedButtons::default();
            for &button in pressed {
                b.press(button, 1, (0, 0));
            }
            assert_eq!(b.held(), Some((1, expected)), "pressed={pressed:?}");
        }
    }

    #[test]
    fn test_キャプチャ喪失時は全ボタンを最後のセル座標で取り出す() {
        let mut b = ReportedButtons::default();
        b.press(0, 5, (1, 1));
        b.press(2, 5, (1, 2));
        b.moved((9, 30));
        assert_eq!(b.take_all(), Some((5, 0b101, (9, 30))));
        assert!(b.is_empty());
        assert_eq!(b.take_all(), None, "取り出し後は空");
    }

    // --- viewport_contains ---

    #[test]
    fn test_履歴なしでビューポート行がそのままstable_rowになる() {
        // history_size=0, display_offset=0 → stable_row = viewport_row
        let sel = make_selection((5, 0), (7, 10));
        assert!(sel.viewport_contains(6, 5, 0, 0), "選択範囲内");
        assert!(!sel.viewport_contains(4, 5, 0, 0), "選択範囲外");
    }

    #[test]
    fn test_ホイールスクロールで選択がコンテンツに追従する() {
        // history_size=50 で、display_offset=0 のときに画面 row 5-7 を選択
        // stable_row = 5 + 50 - 0 = 55, 57
        let sel = make_selection((55, 0), (57, 10));
        // display_offset=3 で上スクロール → viewport row 8 の stable_row = 8 + 50 - 3 = 55
        assert!(sel.viewport_contains(8, 5, 50, 3), "row 8 は stable_row 55 の内容");
        assert!(!sel.viewport_contains(5, 5, 50, 3), "row 5 は stable_row 52 で範囲外");
    }

    #[test]
    fn test_出力スクロールで選択がコンテンツに追従する() {
        // history_size=50 で画面 row 5 を選択 → stable_row = 55
        let sel = make_selection((55, 0), (57, 10));
        // 新しい出力で history_size が 53 に増加（3行スクロール）、display_offset=0
        // 元の stable_row 55 のコンテンツはビューポート row 2 に移動: 2 + 53 - 0 = 55
        assert!(sel.viewport_contains(2, 5, 53, 0), "3行出力後、row 2 が stable_row 55");
        assert!(!sel.viewport_contains(5, 5, 53, 0), "row 5 は stable_row 58 で範囲外");
    }

    #[test]
    fn test_選択が画面外ならfalse() {
        // stable_row 55-57 の選択、history_size=100, display_offset=0
        // viewport_row 55 → stable_row = 55 + 100 = 155 ≠ 55
        let sel = make_selection((55, 0), (57, 10));
        assert!(!sel.viewport_contains(55, 5, 100, 0), "stable_row が一致しないので範囲外");
    }
}
