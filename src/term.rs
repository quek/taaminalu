use std::sync::{Arc, Mutex};

use alacritty_terminal::event::{Event, EventListener, WindowSize};
use alacritty_terminal::grid::{Dimensions, Scroll};
use alacritty_terminal::index::{Column, Line};
use alacritty_terminal::term::cell::Flags;
use alacritty_terminal::term::Config;
use alacritty_terminal::term::Term;
use alacritty_terminal::term::TermMode;
use alacritty_terminal::vte::ansi::{Processor, Rgb};

use windows::Win32::System::DataExchange::{
    CloseClipboard, EmptyClipboard, OpenClipboard, SetClipboardData,
};
use windows::Win32::System::Memory::{
    GlobalAlloc, GlobalLock, GlobalUnlock, GMEM_MOVEABLE,
};
use windows::Win32::System::Ole::CF_UNICODETEXT;

/// 端末応答（問い合わせへの返答）。alacritty_terminal が生成し、PTY に書き戻す。
enum TermReply {
    /// そのまま書き戻す文字列（DA, DSR, DECRQM, kitty キーボード問い合わせ等）
    Text(String),
    /// 色問い合わせ（OSC 4/10/11/12）。色インデックスと応答フォーマッタ。
    Color(usize, Arc<dyn Fn(Rgb) -> String + Sync + Send>),
    /// テキスト領域のピクセルサイズ問い合わせ（CSI 14 t）
    TextAreaSize(Arc<dyn Fn(WindowSize) -> String + Sync + Send>),
}

/// alacritty_terminal のイベントリスナー
/// - OSC 52 (ClipboardStore) で Windows クリップボードに書き込む
/// - 端末応答を溜め、TermWrapper::drain_replies で取り出させる
/// - ClipboardLoad（OSC 52 読み取り）には応答しない（Alacritty 既定の OnlyCopy と同じ。
///   クリップボードの中身を端末内アプリに読ませない）
pub struct TermEventListener {
    replies: Arc<Mutex<Vec<TermReply>>>,
}

impl EventListener for TermEventListener {
    fn send_event(&self, event: Event) {
        let reply = match event {
            Event::ClipboardStore(_, text) => {
                set_clipboard_text(&text);
                return;
            }
            Event::PtyWrite(text) => TermReply::Text(text),
            Event::ColorRequest(index, format) => TermReply::Color(index, format),
            Event::TextAreaSizeRequest(format) => TermReply::TextAreaSize(format),
            _ => return,
        };
        self.replies.lock().unwrap().push(reply);
    }
}

/// Windows クリップボードにテキストを書き込む
pub fn set_clipboard_text(text: &str) {
    unsafe {
        if OpenClipboard(None).is_err() {
            return;
        }
        let _ = EmptyClipboard();

        let wide: Vec<u16> = text.encode_utf16().chain(std::iter::once(0)).collect();
        let byte_len = wide.len() * 2;
        let hmem = GlobalAlloc(GMEM_MOVEABLE, byte_len);
        if let Ok(hmem) = hmem {
            let ptr = GlobalLock(hmem) as *mut u16;
            if !ptr.is_null() {
                std::ptr::copy_nonoverlapping(wide.as_ptr(), ptr, wide.len());
                let _ = GlobalUnlock(hmem);
                let _ = SetClipboardData(CF_UNICODETEXT.0 as u32, Some(windows::Win32::Foundation::HANDLE(hmem.0)));
            }
        }
        let _ = CloseClipboard();
    }
}

/// ターミナルサイズ
pub struct TermSize {
    pub cols: usize,
    pub rows: usize,
}

impl Dimensions for TermSize {
    fn total_lines(&self) -> usize {
        self.rows
    }
    fn screen_lines(&self) -> usize {
        self.rows
    }
    fn columns(&self) -> usize {
        self.cols
    }
}

/// alacritty_terminal のラッパー
pub struct TermWrapper {
    term: Term<TermEventListener>,
    parser: Processor,
    /// TermEventListener と共有する端末応答キュー
    replies: Arc<Mutex<Vec<TermReply>>>,
}

impl TermWrapper {
    pub fn new(cols: usize, rows: usize) -> Self {
        let size = TermSize { cols, rows };
        let config = Config::default();
        let replies = Arc::new(Mutex::new(Vec::new()));
        let listener = TermEventListener { replies: Arc::clone(&replies) };
        let term = Term::new(config, &size, listener);
        Self {
            term,
            parser: Processor::new(),
            replies,
        }
    }

    /// PTY から受信したバイト列を処理
    pub fn process(&mut self, bytes: &[u8]) {
        self.parser.advance(&mut self.term, bytes);
    }

    /// 溜まった端末応答をバイト列に変換して `out` に追記し、キューを空にする。
    /// `cell_px` はセルのピクセル寸法 (幅, 高さ)。CSI 14 t の応答に使う。
    pub fn drain_replies(&self, cell_px: (u16, u16), out: &mut Vec<u8>) {
        let mut replies = self.replies.lock().unwrap();
        for reply in replies.drain(..) {
            let text = match reply {
                TermReply::Text(text) => text,
                // 描画と同じパレットで答える（taaminalu は OSC での色上書きを描画に反映しないため）
                TermReply::Color(index, format) => format(crate::render::palette_rgb(index)),
                TermReply::TextAreaSize(format) => format(WindowSize {
                    num_lines: u16::try_from(self.screen_lines()).unwrap_or(u16::MAX),
                    num_cols: u16::try_from(self.columns()).unwrap_or(u16::MAX),
                    cell_width: cell_px.0,
                    cell_height: cell_px.1,
                }),
            };
            out.extend_from_slice(text.as_bytes());
        }
    }

    /// フォーカス変化の報告シーケンス（DECSET 1004 有効時のみ）。
    /// focused=true で `ESC [ I`、false で `ESC [ O`。
    pub fn focus_report(&self, focused: bool) -> Option<&'static [u8]> {
        if !self.term.mode().contains(TermMode::FOCUS_IN_OUT) {
            return None;
        }
        Some(if focused { b"\x1b[I" } else { b"\x1b[O" })
    }

    /// 選択範囲のテキストを抽出
    /// start/end は (stable_row, col) 0-indexed。stable_row はスクロールバック先頭からの絶対行番号。
    /// 行末の空白はトリム、行間は \n で連結。
    pub fn selected_text(&self, start: (usize, usize), end: (usize, usize)) -> String {
        let grid = self.term.grid();
        let cols = grid.columns();
        let history_size = grid.total_lines().saturating_sub(grid.screen_lines());

        // start/end を正規化
        let (start, end) = if start.0 < end.0 || (start.0 == end.0 && start.1 <= end.1) {
            (start, end)
        } else {
            (end, start)
        };

        let mut result = String::new();
        for stable_row in start.0..=end.0 {
            // stable_row → Line index: Line(stable_row as i32 - history_size as i32)
            let line_idx = stable_row as i32 - history_size as i32;
            let row = &grid[Line(line_idx)];
            let col_start = if stable_row == start.0 { start.1 } else { 0 };
            let col_end = if stable_row == end.0 { end.1 } else { cols.saturating_sub(1) };

            let mut line = String::new();
            for col in col_start..=col_end.min(cols.saturating_sub(1)) {
                let cell = &row[Column(col)];
                if cell.flags.contains(Flags::WIDE_CHAR_SPACER) {
                    continue;
                }
                line.push(cell.c);
            }
            let trimmed = line.trim_end();
            result.push_str(trimmed);
            if stable_row < end.0 {
                result.push('\n');
            }
        }
        result
    }

    /// 全画面テキストを UTF-16 で `out` に書き出し、カーソル位置の ACP を返す。
    ///
    /// ACP の単位は **UTF-16 コードユニット**。`GetText` / `GetEndACP` が扱う単位と
    /// 同じにしないと、非 BMP 文字（絵文字等）が画面にあるだけで TSF に見せる文書と
    /// カーソル位置がずれる。テキストと ACP を 1 パスで同時に作ることで、
    /// 単位のずれを構造的に起こせないようにしている。
    ///
    /// 各行は wide char spacer（全角文字の 2 セル目）をスキップした実文字の列で、
    /// 行間は '\n' で連結する（行末トリムはしない）。
    pub fn screen_text_utf16(&self, out: &mut Vec<u16>) -> usize {
        let grid = self.term.grid();
        let cols = grid.columns();
        let lines = grid.screen_lines();
        let (cursor_row, cursor_col) = self.cursor_cell();

        out.clear();
        let mut cursor_acp = None;
        let mut buf = [0u16; 2];

        for line_idx in 0..lines {
            let row = &grid[Line(line_idx as i32)];
            for col in 0..cols {
                if cursor_acp.is_none() && line_idx == cursor_row && col == cursor_col {
                    cursor_acp = Some(out.len());
                }
                let cell = &row[Column(col)];
                if cell.flags.contains(Flags::WIDE_CHAR_SPACER) {
                    continue;
                }
                out.extend_from_slice(cell.c.encode_utf16(&mut buf));
            }
            // カーソルが行末（col == cols）にある場合は行の終端が ACP
            if cursor_acp.is_none() && line_idx == cursor_row {
                cursor_acp = Some(out.len());
            }
            if line_idx + 1 < lines {
                out.push(u16::from(b'\n'));
            }
        }

        // カーソル行が画面外だった場合は末尾に丸める
        cursor_acp.unwrap_or(out.len())
    }

    /// カーソルのセル座標 (row, col)。wide char spacer 上なら本体セルにスナップする。
    fn cursor_cell(&self) -> (usize, usize) {
        let grid = self.term.grid();
        let (row, mut col) = self.cursor_pos();
        if col > 0 && col < grid.columns() && row < grid.screen_lines() {
            let cell = &grid[Line(row as i32)][Column(col)];
            if cell.flags.contains(Flags::WIDE_CHAR_SPACER) {
                col -= 1;
            }
        }
        (row, col)
    }

    /// グリッド座標 (row, col) を ACP（UTF-16 コードユニット単位）に変換
    pub fn grid_to_acp(&self, target_row: usize, target_col: usize) -> usize {
        let grid = self.term.grid();
        let cols = grid.columns();
        let lines = grid.screen_lines();
        let mut acp = 0usize;

        for line_idx in 0..target_row.min(lines) {
            let row = &grid[Line(line_idx as i32)];
            for col in 0..cols {
                let cell = &row[Column(col)];
                if !cell.flags.contains(Flags::WIDE_CHAR_SPACER) {
                    acp += cell.c.len_utf16();
                }
            }
            acp += 1; // '\n'
        }

        if target_row >= lines {
            return acp;
        }

        // target_row の中で target_col まで
        let row = &grid[Line(target_row as i32)];
        for col in 0..target_col.min(cols) {
            let cell = &row[Column(col)];
            if !cell.flags.contains(Flags::WIDE_CHAR_SPACER) {
                acp += cell.c.len_utf16();
            }
        }

        acp
    }

    /// カーソル位置 (row, col) 0-indexed
    pub fn cursor_pos(&self) -> (usize, usize) {
        let point = self.term.grid().cursor.point;
        (point.line.0 as usize, point.column.0)
    }

    /// カーソルが表示状態か（DECTCEM: ESC[?25h/l）
    pub fn is_cursor_visible(&self) -> bool {
        self.term.mode().contains(TermMode::SHOW_CURSOR)
    }

    /// ACP（UTF-16 コードユニット単位）をグリッド座標 (row, col) に逆変換
    pub fn acp_to_grid(&self, target_acp: usize) -> (usize, usize) {
        let grid = self.term.grid();
        let cols = grid.columns();
        let lines = grid.screen_lines();
        let mut acp = 0usize;

        for line_idx in 0..lines {
            let row = &grid[Line(line_idx as i32)];
            for col in 0..cols {
                let cell = &row[Column(col)];
                // spacer 位置は本体セルに含まれるので返さない
                if cell.flags.contains(Flags::WIDE_CHAR_SPACER) {
                    continue;
                }
                // 非 BMP 文字では acp が 2 ずつ進むため == ではなく >= で判定する
                if acp >= target_acp {
                    return (line_idx, col);
                }
                acp += cell.c.len_utf16();
            }
            // '\n' のカウント
            if acp >= target_acp {
                return (line_idx, cols);
            }
            acp += 1; // '\n'
        }

        // 末尾を超えた場合
        let last_line = if lines > 0 { lines - 1 } else { 0 };
        (last_line, cols)
    }

    /// 指定位置の単語の列範囲を返す (start_col, end_col)
    /// 単語境界文字: WezTerm 準拠 (スペース、タブ、括弧、引用符など)
    pub fn word_boundary(&self, row: usize, col: usize) -> (usize, usize) {
        const BOUNDARY: &str = " \t\n{[}]()'\"`,;:|<>";

        let grid = self.term.grid();
        let cols_count = grid.columns();
        let lines = grid.screen_lines();
        if row >= lines || col >= cols_count {
            return (col, col);
        }

        let display_offset = grid.display_offset() as i32;
        let row_data = &grid[Line(row as i32 - display_offset)];
        let click_cell = &row_data[Column(col)];

        // WIDE_CHAR_SPACER 上をクリックした場合、本体セルにスナップ
        let col = if click_cell.flags.contains(Flags::WIDE_CHAR_SPACER) && col > 0 {
            col - 1
        } else {
            col
        };
        let click_char = row_data[Column(col)].c;

        // クリック位置が境界文字なら、同じ境界文字の連続を選択
        let is_boundary = BOUNDARY.contains(click_char);

        // 左方向に走査
        let mut start_col = col;
        while start_col > 0 {
            let prev = start_col - 1;
            let cell = &row_data[Column(prev)];
            if cell.flags.contains(Flags::WIDE_CHAR_SPACER) {
                start_col = prev;
                continue;
            }
            if is_boundary != BOUNDARY.contains(cell.c) {
                break;
            }
            start_col = prev;
        }

        // 右方向に走査
        let mut end_col = col;
        while end_col + 1 < cols_count {
            let next = end_col + 1;
            let cell = &row_data[Column(next)];
            if cell.flags.contains(Flags::WIDE_CHAR_SPACER) {
                end_col = next;
                continue;
            }
            if is_boundary != BOUNDARY.contains(cell.c) {
                break;
            }
            end_col = next;
        }

        (start_col, end_col)
    }

    /// リサイズ
    pub fn resize(&mut self, cols: usize, rows: usize) {
        self.term.resize(TermSize { cols, rows });
    }

    pub fn screen_lines(&self) -> usize {
        self.term.grid().screen_lines()
    }

    pub fn columns(&self) -> usize {
        self.term.grid().columns()
    }

    /// 内部 Term への参照（render で Grid にアクセスするため）
    pub fn inner(&self) -> &Term<TermEventListener> {
        &self.term
    }

    /// スクロールバック表示を移動
    pub fn scroll_display(&mut self, scroll: Scroll) {
        self.term.scroll_display(scroll);
    }

    /// 現在の表示オフセット（0 = 最下部、値が大きいほど履歴方向）
    pub fn display_offset(&self) -> usize {
        self.term.grid().display_offset()
    }

    /// スクロールバック履歴の行数
    pub fn history_size(&self) -> usize {
        self.term.grid().total_lines().saturating_sub(self.term.grid().screen_lines())
    }

    /// ALT_SCREEN モードかどうか
    pub fn is_alt_screen(&self) -> bool {
        self.term.mode().contains(TermMode::ALT_SCREEN)
    }

    /// マウスレポートが有効か（DECSET 1000/1002/1003 のいずれか）
    pub fn is_mouse_reporting(&self) -> bool {
        self.term.mode().intersects(TermMode::MOUSE_MODE)
    }

    /// SGR マウスエンコード（DECSET 1006）が有効か
    pub fn is_sgr_mouse(&self) -> bool {
        self.term.mode().contains(TermMode::SGR_MOUSE)
    }

    /// ボタン押下中モーション報告（DECSET 1002）が有効か
    pub fn is_mouse_drag(&self) -> bool {
        self.term.mode().contains(TermMode::MOUSE_DRAG)
    }

    /// 全モーション報告（DECSET 1003）が有効か
    pub fn is_mouse_motion(&self) -> bool {
        self.term.mode().contains(TermMode::MOUSE_MOTION)
    }

    /// alternate scroll（DECSET 1007）が有効か
    pub fn is_alternate_scroll(&self) -> bool {
        self.term.mode().contains(TermMode::ALTERNATE_SCROLL)
    }

    /// アプリケーションカーソルキーモード（DECCKM: DECSET 1）が有効か
    pub fn is_app_cursor(&self) -> bool {
        self.term.mode().contains(TermMode::APP_CURSOR)
    }

    /// スクロールバックを解除して最下部に戻る
    pub fn scroll_to_bottom(&mut self) {
        self.term.scroll_display(Scroll::Bottom);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// 画面行数を超える行を送り込んでスクロールバック履歴を作る
    fn fill_history(term: &mut TermWrapper, extra_lines: usize) {
        let total = term.screen_lines() + extra_lines;
        for i in 0..total {
            let line = format!("line {i}\r\n");
            term.process(line.as_bytes());
        }
    }

    // --- 端末応答（PtyWrite / ColorRequest / TextAreaSizeRequest）---

    /// 80x24、セル 9x18px の端末に `input` を流し、PTY へ書き戻す応答を返す
    fn replies_for(input: &[u8]) -> String {
        let mut term = TermWrapper::new(80, 24);
        term.process(input);
        let mut out = Vec::new();
        term.drain_replies((9, 18), &mut out);
        String::from_utf8(out).unwrap()
    }

    #[test]
    fn test_端末問い合わせに応答を返す() {
        let cases: [(&[u8], &str); 9] = [
            (b"\x1b[c", "\x1b[?6c"),                                    // DA1
            (b"\x1b[6n", "\x1b[1;1R"),                                   // DSR カーソル位置
            (b"\x1b[18t", "\x1b[8;24;80t"),                              // テキスト領域（文字数）
            (b"\x1b[?1003h\x1b[?1003$p", "\x1b[?1003;1$y"),              // DECRQM
            (b"\x1b]10;?\x07", "\x1b]10;rgb:cccc/cccc/cccc\x07"),        // 前景色
            (b"\x1b]11;?\x07", "\x1b]11;rgb:0c0c/0c0c/0c0c\x07"),        // 背景色
            (b"\x1b]12;?\x07", "\x1b]12;rgb:cccc/cccc/cccc\x07"),        // カーソル色
            (b"\x1b]4;1;?\x07", "\x1b]4;1;rgb:c5c5/0f0f/1f1f\x07"),      // パレット 1 (Red)
            (b"\x1b[14t", "\x1b[4;432;720t"),                            // テキスト領域（px）= 24*18, 80*9
        ];
        for (input, expected) in cases {
            assert_eq!(replies_for(input), expected, "input={:?}", String::from_utf8_lossy(input));
        }
    }

    #[test]
    fn test_複数の問い合わせには受信順に応答する() {
        assert_eq!(replies_for(b"\x1b[c\x1b[6n"), "\x1b[?6c\x1b[1;1R");
    }

    #[test]
    fn test_osc52のクリップボード読み取りには応答しない() {
        assert_eq!(replies_for(b"\x1b]52;c;?\x07"), "");
    }

    #[test]
    fn test_応答は一度取り出すと空になる() {
        let mut term = TermWrapper::new(80, 24);
        term.process(b"\x1b[c");
        let mut first = Vec::new();
        term.drain_replies((9, 18), &mut first);
        let mut second = Vec::new();
        term.drain_replies((9, 18), &mut second);
        assert_eq!((first.as_slice(), second.as_slice()), (b"\x1b[?6c".as_slice(), b"".as_slice()));
    }

    // --- フォーカス報告（DECSET 1004）---

    #[test]
    fn test_フォーカス報告は1004有効時だけ送る() {
        let mut term = TermWrapper::new(80, 24);
        assert_eq!((term.focus_report(true), term.focus_report(false)), (None, None), "1004 無効時");
        term.process(b"\x1b[?1004h");
        assert_eq!(
            (term.focus_report(true), term.focus_report(false)),
            (Some(b"\x1b[I".as_slice()), Some(b"\x1b[O".as_slice())),
            "1004 有効時"
        );
        term.process(b"\x1b[?1004l");
        assert_eq!((term.focus_report(true), term.focus_report(false)), (None, None), "1004 解除後");
    }

    #[test]
    fn test_初期状態のdisplay_offsetは0() {
        let term = TermWrapper::new(80, 24);
        assert_eq!(term.display_offset(), 0);
    }

    #[test]
    fn test_履歴がある状態で上スクロールするとdisplay_offsetが増加() {
        let mut term = TermWrapper::new(80, 24);
        fill_history(&mut term, 50);

        term.scroll_display(Scroll::Delta(3));
        assert!(term.display_offset() > 0, "上スクロール後に display_offset > 0 であるべき");
    }

    #[test]
    fn test_スクロール後に下スクロールするとdisplay_offsetが減少() {
        let mut term = TermWrapper::new(80, 24);
        fill_history(&mut term, 50);

        // まず上にスクロール
        term.scroll_display(Scroll::Delta(10));
        let offset_after_up = term.display_offset();

        // 下にスクロール
        term.scroll_display(Scroll::Delta(-3));
        assert!(term.display_offset() < offset_after_up, "下スクロール後に display_offset が減少するべき");
    }

    #[test]
    fn test_最下部でさらに下スクロールしても0のまま() {
        let mut term = TermWrapper::new(80, 24);
        fill_history(&mut term, 50);

        // 最下部（初期状態）でさらに下へ
        term.scroll_display(Scroll::Delta(-10));
        assert_eq!(term.display_offset(), 0, "最下部でさらに下スクロールしても 0 のまま");
    }

    #[test]
    fn test_is_alt_screenのデフォルトはfalse() {
        let term = TermWrapper::new(80, 24);
        assert!(!term.is_alt_screen());
    }

    // --- マウスモード判定アクセサ ---

    #[test]
    fn test_マウスレポートのデフォルトはoff() {
        let term = TermWrapper::new(80, 24);
        assert!(!term.is_mouse_reporting());
        assert!(!term.is_sgr_mouse());
        assert!(!term.is_mouse_drag());
        assert!(!term.is_mouse_motion());
    }

    #[test]
    fn test_decset1000でマウスレポートが有効になり1000lで無効に戻る() {
        let mut term = TermWrapper::new(80, 24);
        term.process(b"\x1b[?1000h");
        assert!(term.is_mouse_reporting(), "1000h でレポート有効");
        term.process(b"\x1b[?1000l");
        assert!(!term.is_mouse_reporting(), "1000l でレポート無効");
    }

    #[test]
    fn test_decset1002でドラッグ報告が有効になる() {
        let mut term = TermWrapper::new(80, 24);
        term.process(b"\x1b[?1002h");
        assert!(term.is_mouse_drag());
        assert!(term.is_mouse_reporting(), "1002 も MOUSE_MODE に含まれる");
    }

    #[test]
    fn test_decset1003で全モーション報告が有効になる() {
        let mut term = TermWrapper::new(80, 24);
        term.process(b"\x1b[?1003h");
        assert!(term.is_mouse_motion());
        assert!(term.is_mouse_reporting());
    }

    #[test]
    fn test_decset1006でsgrマウスが有効になる() {
        let mut term = TermWrapper::new(80, 24);
        term.process(b"\x1b[?1006h");
        assert!(term.is_sgr_mouse());
        term.process(b"\x1b[?1006l");
        assert!(!term.is_sgr_mouse());
    }

    #[test]
    fn test_alternate_scrollのデフォルトはonで1007lで無効になる() {
        let mut term = TermWrapper::new(80, 24);
        // alacritty_terminal の TermMode::default() は ALTERNATE_SCROLL を含む
        assert!(term.is_alternate_scroll(), "1007 はデフォルト ON");
        term.process(b"\x1b[?1007l");
        assert!(!term.is_alternate_scroll(), "1007l で無効化");
    }

    #[test]
    fn test_decckmでアプリケーションカーソルキーが有効になる() {
        let mut term = TermWrapper::new(80, 24);
        assert!(!term.is_app_cursor(), "DECCKM はデフォルト OFF");
        term.process(b"\x1b[?1h");
        assert!(term.is_app_cursor(), "1h(DECCKM) でアプリケーションカーソルキー有効");
        term.process(b"\x1b[?1l");
        assert!(!term.is_app_cursor());
    }

    // --- scroll_to_bottom ---

    #[test]
    fn test_スクロールバック中にscroll_to_bottomでオフセットが0になる() {
        let mut term = TermWrapper::new(80, 24);
        fill_history(&mut term, 50);

        // スクロールバック中
        term.scroll_display(Scroll::Delta(10));
        assert!(term.display_offset() > 0, "前提: スクロールバック中");

        // Act
        term.scroll_to_bottom();

        // Assert
        assert_eq!(term.display_offset(), 0, "scroll_to_bottom 後は最下部に戻るべき");
    }

    #[test]
    fn test_最下部でscroll_to_bottomしても0のまま() {
        let mut term = TermWrapper::new(80, 24);
        fill_history(&mut term, 50);

        // 最下部（display_offset = 0）
        assert_eq!(term.display_offset(), 0, "前提: 最下部");

        // Act
        term.scroll_to_bottom();

        // Assert
        assert_eq!(term.display_offset(), 0, "最下部のまま");
    }

    #[test]
    fn test_selected_textがstable_rowで正しいテキストを返す() {
        let mut term = TermWrapper::new(80, 24);
        // "line 0" ~ "line 73" を書き込む（24行画面 + 50行の履歴）
        fill_history(&mut term, 50);
        let history = term.history_size();
        // history_size=50, "line 0" は stable_row=0, "line 40" は stable_row=40

        // stable_row=40 の先頭数文字を選択
        let text = term.selected_text((40, 0), (40, 6));
        assert!(
            text.starts_with("line 4"),
            "stable_row=40 は 'line 4x' であるべきだが実際は: '{text}' (history_size={history})"
        );
    }

    #[test]
    fn test_スクロールバック時にword_boundaryがビューポート相対で正しい境界を返す() {
        let mut term = TermWrapper::new(80, 24);
        // 履歴行: "hello world N" (50行)
        for i in 0..50 {
            term.process(format!("hello world {i}\r\n").as_bytes());
        }
        // 画面行: "hi there N" (24行)
        for i in 0..24 {
            term.process(format!("hi there {i}\r\n").as_bytes());
        }

        // display_offset=0: row=0 は "hi there X" → word_boundary(0,0) = (0, 1) "hi"
        // 10行上にスクロール → row=0 は "hello world X" → word_boundary(0,0) = (0, 4) "hello"
        term.scroll_display(Scroll::Delta(10));

        let (start, end) = term.word_boundary(0, 0);
        assert_eq!(start, 0, "単語の開始列");
        assert_eq!(end, 4, "'hello' の終了列 (0-indexed) であるべき");
    }
}
