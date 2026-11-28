use std::collections::HashMap;
use std::fs;
use std::path::PathBuf;
use std::sync::{Arc, Mutex, OnceLock};
use std::thread;
use std::time::Instant;

use serde::{Deserialize, Serialize};
use windows::Win32::Foundation::{
    CloseHandle, HGLOBAL, HANDLE, HWND, LPARAM, LRESULT, POINT, RECT, WPARAM,
};
use windows::Win32::Graphics::Gdi::{InvalidateRect, ScreenToClient};
use windows::Win32::Storage::FileSystem::ReadFile;
use windows::Win32::System::DataExchange::{
    CloseClipboard, GetClipboardData, IsClipboardFormatAvailable, OpenClipboard,
};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::System::Memory::{GlobalLock, GlobalSize, GlobalUnlock};
use windows::Win32::System::Ole::{CF_BITMAP, CF_UNICODETEXT};
use windows::Win32::System::Threading::{WaitForSingleObject, INFINITE};
use windows::Win32::UI::Input::Ime::{
    CFS_POINT, CANDIDATEFORM, COMPOSITIONFORM,
    ImmGetContext, ImmReleaseContext, ImmSetCandidateWindow, ImmSetCompositionWindow,
};
use windows::Win32::UI::Input::KeyboardAndMouse::*;
use windows::Win32::UI::Shell::{DragAcceptFiles, DragFinish, DragQueryFileW, HDROP};
use windows::Win32::UI::WindowsAndMessaging::*;

use crate::app::{App, Selection, SelectionMode};
use crate::dnd::format_dropped_paths;
use crate::input::{build_key_sequence, get_modifiers, mouse_modifier_bits};
use crate::pty::{ShellType, get_wsl_distros};
use crate::render::TabBarHitResult;
use crate::tab::TabId;
use crate::tsf::TsfContext;

const CLASS_NAME: &str = "TaaminaluWindow";
const WINDOW_TITLE: &str = "taaminalu";
const DEFAULT_WIDTH: i32 = 800;
const DEFAULT_HEIGHT: i32 = 600;

#[derive(Serialize, Deserialize)]
struct WindowGeometry {
    x: i32,
    y: i32,
    width: i32,
    height: i32,
}

fn config_path() -> PathBuf {
    let appdata = std::env::var("APPDATA").unwrap_or_else(|_| ".".to_string());
    PathBuf::from(appdata).join("taaminalu").join("window.json")
}

fn load_geometry() -> Option<WindowGeometry> {
    let path = config_path();
    let data = fs::read_to_string(path).ok()?;
    serde_json::from_str(&data).ok()
}

fn save_geometry(hwnd: HWND) {
    // 最大化・最小化時は保存しない（通常状態のサイズ・位置のみ保存）
    if unsafe { IsZoomed(hwnd) }.as_bool() || unsafe { IsIconic(hwnd) }.as_bool() {
        return;
    }
    let mut rect = RECT::default();
    if unsafe { GetWindowRect(hwnd, &mut rect) }.is_err() {
        return;
    }
    let geo = WindowGeometry {
        x: rect.left,
        y: rect.top,
        width: rect.right - rect.left,
        height: rect.bottom - rect.top,
    };
    let path = config_path();
    if let Some(parent) = path.parent() {
        let _ = fs::create_dir_all(parent);
    }
    if let Ok(json) = serde_json::to_string(&geo) {
        let _ = fs::write(path, json);
    }
}

/// カスタムメッセージ: タブの PTY プロセスが終了 (WPARAM = TabId)
pub const WM_TAB_CLOSED: u32 = WM_USER + 2;
/// カスタムメッセージ: 遅延 PTY 書き込み (composition 終了後)
pub const WM_DEFERRED_PTY_WRITE: u32 = WM_USER + 3;
/// カスタムメッセージ: 端末応答を PTY に書き戻す (WPARAM = TabId)。
/// PTY 読み取りスレッドからは書かず、UI スレッドで書く（読み書きを別スレッドに保つ）
pub const WM_FLUSH_TERM_REPLIES: u32 = WM_USER + 4;
/// タイマー ID: バックスペース遅延送信用
const TIMER_ID_DEFERRED_PTY: usize = 1;
/// タイマー ID: フレーム駆動再描画用（16ms ≒ 60fps で再描画/TSF通知を合体）
const TIMER_ID_FRAME: usize = 2;

// シェル選択メニュー ID
const MENU_ID_WSL_DEFAULT: u32 = 1;
const MENU_ID_CMD: u32 = 2;
const MENU_ID_POWERSHELL: u32 = 3;
// WSL ディストリ用 ID: 100 + index
const MENU_ID_WSL_DISTRO_BASE: u32 = 100;

/// 遅延 PTY 書き込み用バッファ（OnEndComposition から PostMessage 経由で送信）
static DEFERRED_PTY_DATA: OnceLock<Mutex<Vec<u8>>> = OnceLock::new();

/// HWND ごとの TSF コンテキスト
static TSF_CONTEXTS: OnceLock<Mutex<HashMap<isize, TsfContext>>> = OnceLock::new();

pub fn set_tsf_context(hwnd: HWND, ctx: Option<TsfContext>) {
    let map = TSF_CONTEXTS.get_or_init(|| Mutex::new(HashMap::new()));
    let mut map = map.lock().unwrap();
    if let Some(ctx) = ctx {
        map.insert(hwnd.0 as isize, ctx);
    }
}

/// TSF コンテキストにアクセスしてクロージャを実行
fn with_tsf<F, R>(hwnd: HWND, f: F) -> Option<R>
where
    F: FnOnce(&TsfContext) -> R,
{
    let map = TSF_CONTEXTS.get()?;
    let map = map.lock().unwrap();
    map.get(&(hwnd.0 as isize)).map(f)
}

fn notify_tsf_change(hwnd: HWND) {
    with_tsf(hwnd, |ctx| ctx.notify_change());
}

fn notify_tsf_layout_change(hwnd: HWND) {
    with_tsf(hwnd, |ctx| ctx.notify_layout_change());
}

fn is_composing(hwnd: HWND) -> bool {
    with_tsf(hwnd, |ctx| ctx.is_composing()).unwrap_or(false)
}

fn get_preedit(hwnd: HWND) -> String {
    with_tsf(hwnd, |ctx| ctx.preedit()).unwrap_or_default()
}

/// 遅延 PTY 書き込みデータの消費位置
static DEFERRED_PTY_OFFSET: OnceLock<Mutex<usize>> = OnceLock::new();

/// composition 終了時の PTY 書き込みを遅延実行する。
/// OnEndComposition は TSF の RequestLock/OnLockGranted コールバック内で呼ばれるため、
/// その中で write_pty すると ConPTY エコー→画面再描画のタイミング問題が起きる。
/// PostMessage で遅延することで、TSF ロック完了後に書き込む。
pub fn post_deferred_pty_write(hwnd: HWND, data: Vec<u8>) {
    let store = DEFERRED_PTY_DATA.get_or_init(|| Mutex::new(Vec::new()));
    *store.lock().unwrap() = data;
    *DEFERRED_PTY_OFFSET.get_or_init(|| Mutex::new(0)).lock().unwrap() = 0;
    unsafe {
        let _ = PostMessageW(Some(hwnd), WM_DEFERRED_PTY_WRITE, WPARAM(0), LPARAM(0));
    }
}

/// 遅延 PTY 書き込みバッファから1チャンクを送信する。
/// バックスペース(\x7f)は1個ずつ50ms間隔で送信（ConPTY の制約）。
/// テキスト部分はまとめて送信。
fn send_deferred_pty_chunk(hwnd: HWND) {
    let store = DEFERRED_PTY_DATA.get_or_init(|| Mutex::new(Vec::new()));
    let offset_store = DEFERRED_PTY_OFFSET.get_or_init(|| Mutex::new(0));
    let data = store.lock().unwrap();
    let mut offset = offset_store.lock().unwrap();

    if *offset >= data.len() {
        return;
    }

    if data[*offset] == 0x7f {
        // バックスペース1個を送信
        if let Some(app) = get_app(hwnd) {
            let app = app.lock().unwrap();
            let _ = app.write_pty(&[0x7f]);
        }
        *offset += 1;
        // まだデータが残っていればタイマーで次のチャンク
        if *offset < data.len() {
            unsafe {
                use windows::Win32::UI::WindowsAndMessaging::SetTimer;
                SetTimer(Some(hwnd), TIMER_ID_DEFERRED_PTY, 50, None);
            }
        }
    } else {
        // テキスト部分を一括送信
        if let Some(app) = get_app(hwnd) {
            let app = app.lock().unwrap();
            let _ = app.write_pty(&data[*offset..]);
        }
        *offset = data.len();
    }
}

/// 再描画要求 + TSF テキスト変更通知
fn repaint(hwnd: HWND) {
    unsafe { let _ = InvalidateRect(Some(hwnd), None, false); }
    notify_tsf_change(hwnd);
}

/// IMM32 API で候補ウィンドウ・変換ウィンドウの位置をカーソル位置に設定
fn update_ime_position(hwnd: HWND) {
    let app = get_app(hwnd);
    let Some(app) = app else { return };
    let app = app.lock().unwrap();
    let (cell_w, cell_h) = app.cell_size();
    let (_, grid_y) = app.grid_origin();
    let (cursor_row, cursor_col) = app.active().term.cursor_pos();
    let x = (cursor_col as f32 * cell_w) as i32;
    let y = (cursor_row as f32 * cell_h) as i32 + grid_y as i32;
    drop(app);

    let pt = POINT { x, y };
    unsafe {
        let himc = ImmGetContext(hwnd);
        if !himc.0.is_null() {
            let _ = ImmSetCompositionWindow(
                himc,
                &COMPOSITIONFORM {
                    dwStyle: CFS_POINT,
                    ptCurrentPos: pt,
                    ..Default::default()
                },
            );
            let _ = ImmSetCandidateWindow(
                himc,
                &CANDIDATEFORM {
                    dwIndex: 0,
                    dwStyle: CFS_POINT,
                    ptCurrentPos: POINT { x: pt.x, y: pt.y + cell_h as i32 },
                    ..Default::default()
                },
            );
            let _ = ImmReleaseContext(hwnd, himc);
        }
    }
}

pub fn create_window(app: Arc<Mutex<App>>) -> windows::core::Result<HWND> {
    let class_name_wide: Vec<u16> = CLASS_NAME.encode_utf16().chain(std::iter::once(0)).collect();
    let title_wide: Vec<u16> = WINDOW_TITLE.encode_utf16().chain(std::iter::once(0)).collect();

    unsafe {
        let hinstance = GetModuleHandleW(None)?;

        let hicon = LoadIconW(
            Some(windows::Win32::Foundation::HINSTANCE(hinstance.0)),
            windows::core::PCWSTR(std::ptr::dangling::<u16>()), // MAKEINTRESOURCE(1)
        )
        .unwrap_or_default();

        let wc = WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
            style: CS_HREDRAW | CS_VREDRAW,
            lpfnWndProc: Some(wnd_proc),
            hInstance: hinstance.into(),
            lpszClassName: windows::core::PCWSTR(class_name_wide.as_ptr()),
            hCursor: LoadCursorW(None, IDC_ARROW)?,
            hIcon: hicon,
            hIconSm: hicon,
            ..Default::default()
        };

        RegisterClassExW(&wc);

        let app_ptr = Box::into_raw(Box::new(app));

        let (x, y, w, h) = match load_geometry() {
            Some(geo) => (geo.x, geo.y, geo.width, geo.height),
            None => (CW_USEDEFAULT, CW_USEDEFAULT, DEFAULT_WIDTH, DEFAULT_HEIGHT),
        };

        let hwnd = CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            windows::core::PCWSTR(class_name_wide.as_ptr()),
            windows::core::PCWSTR(title_wide.as_ptr()),
            WS_OVERLAPPEDWINDOW | WS_VISIBLE,
            x,
            y,
            w,
            h,
            None,
            None,
            Some(hinstance.into()),
            Some(app_ptr as *const _),
        )?;

        Ok(hwnd)
    }
}

/// TSF にキーを先にルーティングするメッセージループ。
/// `ITfKeystrokeMgr` が TSF/TIP にキーを渡し、TSF が処理した場合は
/// `TranslateMessage` をスキップする（IMM32 フォールバックを防ぐ）。
pub fn run_message_loop(keystroke_mgr: Option<windows::Win32::UI::TextServices::ITfKeystrokeMgr>) {
    let mut msg = MSG::default();
    unsafe {
        while GetMessageW(&mut msg, None, 0, 0).as_bool() {
            let mut eaten = false;
            if let Some(ref km) = keystroke_mgr {
                match msg.message {
                    WM_KEYDOWN => {
                        if let Ok(f) = km.TestKeyDown(msg.wParam, msg.lParam)
                            && f.as_bool()
                        {
                            let _ = km.KeyDown(msg.wParam, msg.lParam);
                            eaten = true;
                        }
                    }
                    WM_KEYUP => {
                        if let Ok(f) = km.TestKeyUp(msg.wParam, msg.lParam)
                            && f.as_bool()
                        {
                            let _ = km.KeyUp(msg.wParam, msg.lParam);
                            eaten = true;
                        }
                    }
                    _ => {}
                }
            }
            if !eaten {
                let _ = TranslateMessage(&msg);
                DispatchMessageW(&msg);
            }
        }
    }
}

/// PTY 読み取りスレッドを起動
pub(crate) fn start_pty_reader(
    app: Arc<Mutex<App>>,
    hwnd: HWND,
    read_handle: HANDLE,
    tab_id: TabId,
) {
    let hwnd_val = hwnd.0 as usize;
    let handle_val = read_handle.0 as usize;

    thread::spawn(move || {
        let hwnd = HWND(hwnd_val as *mut _);
        let read_handle = HANDLE(handle_val as *mut _);
        let mut buf = [0u8; 4096];
        loop {
            let mut bytes_read = 0u32;
            let ok = unsafe {
                ReadFile(read_handle, Some(&mut buf), Some(&mut bytes_read), None)
            };
            match ok {
                Ok(()) if bytes_read == 0 => break,
                Ok(()) => {
                    let n = bytes_read as usize;
                    let mut app_lock = app.lock().unwrap();
                    let needs_flush = app_lock.process_pty_output_for_tab(tab_id, &buf[..n]);
                    drop(app_lock);
                    if needs_flush {
                        unsafe {
                            let _ = PostMessageW(
                                Some(hwnd),
                                WM_FLUSH_TERM_REPLIES,
                                WPARAM(tab_id as usize),
                                LPARAM(0),
                            );
                        }
                    }
                    // 再描画は UI スレッドの 16ms フレームタイマーが dirty を見て合体実行する。
                    // ここで PostMessage はしない（大量出力時のメッセージ氾濫を防ぐ）。
                }
                Err(_) => break,
            }
        }
        unsafe {
            let _ = CloseHandle(read_handle);
            // PTY が終了したことを通知
            let _ = PostMessageW(
                Some(hwnd),
                WM_TAB_CLOSED,
                WPARAM(tab_id as usize),
                LPARAM(0),
            );
        }
    });
}

/// プロセス終了を監視するスレッドを起動
/// プロセスが終了したら WM_TAB_CLOSED を送信し、Tab の Drop で ConPTY が閉じられ
/// ReadFile がエラーになってリーダースレッドも終了する
pub(crate) fn start_process_watcher(
    hwnd: HWND,
    process_handle: HANDLE,
    tab_id: TabId,
) {
    let hwnd_val = hwnd.0 as usize;
    let handle_val = process_handle.0 as usize;

    thread::spawn(move || {
        let hwnd = HWND(hwnd_val as *mut _);
        let process_handle = HANDLE(handle_val as *mut _);
        unsafe {
            WaitForSingleObject(process_handle, INFINITE);
            let _ = CloseHandle(process_handle);
            let _ = PostMessageW(
                Some(hwnd),
                WM_TAB_CLOSED,
                WPARAM(tab_id as usize),
                LPARAM(0),
            );
        }
    });
}

unsafe extern "system" fn wnd_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_CREATE => {
            let cs = unsafe { &*(lparam.0 as *const CREATESTRUCTW) };
            let app_ptr = cs.lpCreateParams as *mut Arc<Mutex<App>>;
            unsafe {
                SetWindowLongPtrW(hwnd, GWLP_USERDATA, app_ptr as isize);
                // フレーム駆動の再描画タイマーを起動（16ms ≒ 60fps）。
                // PTY出力ごとの即時再描画ではなく、このタイマーが dirty を見て合体描画する。
                let _ = SetTimer(Some(hwnd), TIMER_ID_FRAME, 16, None);
                // ファイルのドロップを受け付ける（WM_DROPFILES が届くようになる）
                DragAcceptFiles(hwnd, true);
            }
            LRESULT(0)
        }
        WM_SETFOCUS => {
            // TSF ドキュメントマネージャにフォーカスを復元
            // AssociateFocus で自動的に処理されるが、明示的にも呼び出す
            with_tsf(hwnd, |ctx| {
                unsafe { let _ = ctx.thread_mgr.SetFocus(&ctx.doc_mgr); }
            });
            set_window_focus(hwnd, true);
            LRESULT(0)
        }
        WM_KILLFOCUS => {
            // 押下中ボタンの離上を合成し、フォーカスアウト（ESC [ O）を報告する
            set_window_focus(hwnd, false);
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }
        WM_CAPTURECHANGED => {
            // マウスキャプチャを失った（ウィンドウ外で離上を受け取れない）→ 押下中ボタンの離上を合成
            if let Some(app) = get_app(hwnd) {
                let result = app.lock().unwrap().release_reported_buttons();
                ignore_pty_write_error(result);
            }
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }
        WM_FLUSH_TERM_REPLIES => {
            if let Some(app) = get_app(hwnd) {
                let result = app.lock().unwrap().flush_replies(wparam.0 as TabId);
                ignore_pty_write_error(result);
            }
            LRESULT(0)
        }
        WM_IME_STARTCOMPOSITION => {
            update_ime_position(hwnd);
            // TSF が composition を処理するため DefWindowProcW を呼ばない。
            // DefWindowProcW を呼ぶとシステムの composition ウィンドウが表示される。
            LRESULT(0)
        }
        WM_IME_COMPOSITION => {
            update_ime_position(hwnd);
            // TSF が ITextStoreACP 経由で composition を処理するため
            // DefWindowProcW を呼ばない。呼ぶと WM_CHAR が生成されて二重入力になる。
            LRESULT(0)
        }
        WM_PAINT => {
            let preedit = get_preedit(hwnd);
            let app = get_app(hwnd);
            if let Some(app) = app {
                let app = app.lock().unwrap();
                app.paint(hwnd, &preedit);
            }
            LRESULT(0)
        }
        WM_SIZE => {
            let width = (lparam.0 & 0xFFFF) as u32;
            let height = ((lparam.0 >> 16) & 0xFFFF) as u32;
            if width > 0 && height > 0 {
                let app = get_app(hwnd);
                if let Some(app) = app {
                    let mut app = app.lock().unwrap();
                    app.on_resize(width, height);
                }
                // リサイズでカーソルの画面座標が変わる → IME に再レイアウトを促す
                notify_tsf_layout_change(hwnd);
            }
            LRESULT(0)
        }
        WM_MOVE => {
            // ウィンドウ移動でテキストの画面座標が変わる → IME に再レイアウトを促す
            notify_tsf_layout_change(hwnd);
            LRESULT(0)
        }
        WM_CHAR | WM_SYSCHAR => {
            // IME composition 中は WM_CHAR を無視（TSF 経由で処理される）
            if is_composing(hwnd) {
                return LRESULT(0);
            }
            let ch = wparam.0 as u32;
            if let Some(c) = char::from_u32(ch) {
                // VK_BACK は WM_KEYDOWN で処理済み（0x08=BS, 0x7F=DEL 両方をスキップ）
                if c == '\x08' || c == '\x7f' {
                    return LRESULT(0);
                }
                // TSF が有効な場合、非 ASCII の WM_CHAR は TSF の OnEndComposition で
                // 既に PTY に送信済み。TSF が後方互換で生成する WM_CHAR を抑制する。
                if !c.is_ascii() && with_tsf(hwnd, |_| ()).is_some() {
                    return LRESULT(0);
                }
                let app = get_app(hwnd);
                if let Some(app) = app {
                    let mut app = app.lock().unwrap();
                    app.scroll_to_bottom();
                    // Alt が押されていたら ESC プレフィックス付き
                    let alt = (lparam.0 >> 29) & 1 != 0; // bit 29 = context code (Alt)
                    if alt && c.is_ascii() {
                        let mut buf = vec![0x1bu8]; // ESC
                        let mut char_buf = [0u8; 4];
                        let s = c.encode_utf8(&mut char_buf);
                        buf.extend_from_slice(s.as_bytes());
                        let _ = app.write_pty(&buf);
                    } else {
                        let mut buf = [0u8; 4];
                        let s = c.encode_utf8(&mut buf);
                        let _ = app.write_pty(s.as_bytes());
                    }
                }
            }
            LRESULT(0)
        }
        WM_KEYDOWN | WM_SYSKEYDOWN => {
            let vk = VIRTUAL_KEY(wparam.0 as u16);
            let mods = get_modifiers();

            // IME composition 中はキー入力を IME に委ねる（Ctrl 修飾で中断可能）
            if is_composing(hwnd) && !mods.ctrl {
                return unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) };
            }

            // 特殊キーのエスケープシーケンス
            if let Some(seq) = build_key_sequence(vk, &mods) {
                let app = get_app(hwnd);
                if let Some(app) = app {
                    let mut app = app.lock().unwrap();
                    app.scroll_to_bottom();
                    let _ = app.write_pty(&seq);
                }
                return LRESULT(0);
            }

            // Alt+key は WM_SYSCHAR に任せるため DefWindowProc に渡す
            if mods.alt && !mods.ctrl {
                return unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) };
            }

            LRESULT(0)
        }
        WM_LBUTTONDOWN => {
            let px = (lparam.0 & 0xFFFF) as i16;
            let py = ((lparam.0 >> 16) & 0xFFFF) as i16;
            if let Some(app) = get_app(hwnd) {
                let mut app = app.lock().unwrap();
                // マウスモード有効時はレポートを送りローカル選択はしない
                if in_mouse_report_mode(&app, py) {
                    report_press(&mut app, px, py, 0);
                    drop(app);
                    unsafe { SetCapture(hwnd); } // ドラッグ移動・離上を受け取るため
                    return LRESULT(0);
                }
                let (_, grid_y) = app.grid_origin();
                if (py as f32) < grid_y {
                    drop(app);
                    handle_tab_bar_click(hwnd, px as f32, py as f32);
                } else {
                    let had_selection = app.selection.is_some();
                    let grid_pos = app.screen_to_grid(px as f32, py as f32);
                    let current_offset = app.active().term.display_offset();

                    // ダブルクリック判定（500ms 以内・同一セル）
                    let now = Instant::now();
                    let is_double = app.last_click.take().is_some_and(|(time, r, c)| {
                        now.duration_since(time).as_millis() < 500
                            && r == grid_pos.0
                            && c == grid_pos.1
                    });

                    if is_double {
                        // 単語選択
                        let history = app.active().term.history_size();
                        let (sc, ec) = app.active().term.word_boundary(grid_pos.0, grid_pos.1);
                        let stable_row = grid_pos.0 + history - current_offset;
                        let start = (stable_row, sc);
                        let end = (stable_row, ec);
                        app.selection = Some(Selection {
                            start,
                            end,
                            active: true,
                            mode: SelectionMode::Word,
                            origin_word: Some((start, end)),
                        });
                        app.drag_origin = Some((px, py, grid_pos.0, grid_pos.1));
                        // ダブルクリック後の last_click をクリアして
                        // 次のクリックが新規になるようにする
                        app.last_click = None;
                    } else {
                        // 通常クリック
                        app.selection = None;
                        app.drag_origin = Some((px, py, grid_pos.0, grid_pos.1));
                        app.last_click = Some((now, grid_pos.0, grid_pos.1));
                    }

                    drop(app);
                    unsafe { SetCapture(hwnd); }
                    if had_selection || is_double {
                        unsafe { let _ = InvalidateRect(Some(hwnd), None, false); }
                    }
                }
            }
            LRESULT(0)
        }
        WM_MOUSEMOVE => {
            if let Some(app) = get_app(hwnd) {
                let mut app = app.lock().unwrap();
                let px = (lparam.0 & 0xFFFF) as i16;
                let py = ((lparam.0 >> 16) & 0xFFFF) as i16;
                // 押下を報告済みのドラッグ中: Shift・タブバー上・ウィンドウ外でも
                // 押下を報告したタブへモーションを報告する（座標はグリッド内にクランプ）
                if let Some((tab_id, button)) = app.reported.held() {
                    let should_report = app.tabs.iter().find(|t| t.id == tab_id)
                        .is_some_and(|t| t.term.is_mouse_drag() || t.term.is_mouse_motion());
                    if should_report {
                        let cell = send_mouse_report(&mut app, tab_id, px, py, button, MouseEventKind::Motion);
                        app.reported.moved(cell);
                    }
                    return LRESULT(0);
                }
                // ボタン無しのモーション報告（1003=常時）。
                // 押下が報告されていないボタンが押されている＝ローカル選択のドラッグ中なので報告しない。
                let any_button = wparam.0 & (0x0001 | 0x0002 | 0x0010) != 0; // MK_LBUTTON | MK_RBUTTON | MK_MBUTTON
                if !any_button && in_mouse_report_mode(&app, py) {
                    if app.active().term.is_mouse_motion() {
                        // ボタン基本コード 3（encode 側で motion ビット +32 → 35）
                        let tab_id = app.active_tab_id();
                        send_mouse_report(&mut app, tab_id, px, py, 3, MouseEventKind::Motion);
                    }
                    return LRESULT(0);
                }
                let pos = app.screen_to_grid(px as f32, py as f32);
                let current_offset = app.active().term.display_offset();
                let history = app.active().term.history_size();
                // Word モードのドラッグ用: 借用の競合を避けるため必要時のみ先に計算
                let is_word_drag = app.selection.as_ref()
                    .is_some_and(|s| s.active && s.mode == SelectionMode::Word);
                let word_at_pos = if is_word_drag {
                    app.active().term.word_boundary(pos.0, pos.1)
                } else {
                    (0, 0)
                };
                if app.selection.as_ref().is_some_and(|s| s.active) {
                    let stable_pos_row = pos.0 + history - current_offset;
                    if let Some(ref mut sel) = app.selection {
                        if sel.mode == SelectionMode::Word {
                            // Word モード: 単語単位で選択範囲を拡張
                            let (wsc, wec) = word_at_pos;
                            if let Some((origin_start, origin_end)) = sel.origin_word {
                                if stable_pos_row < origin_start.0
                                    || (stable_pos_row == origin_start.0 && wsc < origin_start.1)
                                {
                                    // 起点より前方にドラッグ
                                    sel.start = (stable_pos_row, wsc);
                                    sel.end = origin_end;
                                } else if stable_pos_row > origin_end.0
                                    || (stable_pos_row == origin_end.0 && wec > origin_end.1)
                                {
                                    // 起点より後方にドラッグ
                                    sel.start = origin_start;
                                    sel.end = (stable_pos_row, wec);
                                } else {
                                    // 起点単語内
                                    sel.start = origin_start;
                                    sel.end = origin_end;
                                }
                            }
                        } else {
                            // 通常モード: セル単位で更新
                            sel.end = (stable_pos_row, pos.1);
                        }
                    }
                    drop(app);
                    unsafe { let _ = InvalidateRect(Some(hwnd), None, false); }
                } else if let Some((ox, oy, gr, gc)) = app.drag_origin {
                    // ピクセル単位で少しでも動いたらドラッグ開始
                    if px != ox || py != oy {
                        let history = app.active().term.history_size();
                        let stable_start = (gr + history - current_offset, gc);
                        let stable_end = (pos.0 + history - current_offset, pos.1);
                        app.selection = Some(Selection {
                            start: stable_start,
                            end: stable_end,
                            active: true,
                            mode: SelectionMode::Normal,
                            origin_word: None,
                        });
                        drop(app);
                        unsafe { let _ = InvalidateRect(Some(hwnd), None, false); }
                    }
                }
            }
            LRESULT(0)
        }
        WM_LBUTTONUP => {
            let px = (lparam.0 & 0xFFFF) as i16;
            let py = ((lparam.0 >> 16) & 0xFFFF) as i16;
            if let Some(app) = get_app(hwnd) {
                let mut app = app.lock().unwrap();
                if report_release(&mut app, px, py, 0) {
                    drop(app);
                    release_capture_if_idle(hwnd);
                    return LRESULT(0);
                }
                app.drag_origin = None;
                // 選択範囲があればコピーしてハイライトを残す
                let copy_range = app.selection.as_ref().map(|sel| (sel.start, sel.end));
                if let Some((start, end)) = copy_range {
                    let text = app.active().term.selected_text(start, end);
                    if !text.is_empty() {
                        crate::term::set_clipboard_text(&text);
                    }
                    // ハイライトを残す（次のクリックで消える）
                    if let Some(ref mut sel) = app.selection {
                        sel.active = false;
                    }
                } else {
                    app.selection = None;
                }
            }
            release_capture_if_idle(hwnd);
            LRESULT(0)
        }
        WM_MBUTTONDOWN => {
            let px = (lparam.0 & 0xFFFF) as i16;
            let py = ((lparam.0 >> 16) & 0xFFFF) as i16;
            if let Some(app) = get_app(hwnd) {
                let mut app = app.lock().unwrap();
                if in_mouse_report_mode(&app, py) {
                    report_press(&mut app, px, py, 1);
                    drop(app);
                    unsafe { SetCapture(hwnd); }
                    return LRESULT(0);
                }
            }
            // マウスモード外は従来どおりクリップボード貼り付け
            paste_from_clipboard(hwnd);
            LRESULT(0)
        }
        WM_MBUTTONUP => {
            if handle_report_button_up(hwnd, lparam, 1) {
                return LRESULT(0);
            }
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }
        WM_RBUTTONDOWN => {
            let px = (lparam.0 & 0xFFFF) as i16;
            let py = ((lparam.0 >> 16) & 0xFFFF) as i16;
            if let Some(app) = get_app(hwnd) {
                let mut app = app.lock().unwrap();
                if in_mouse_report_mode(&app, py) {
                    report_press(&mut app, px, py, 2);
                    drop(app);
                    unsafe { SetCapture(hwnd); }
                    return LRESULT(0);
                }
            }
            // マウスモード外は従来どおり既定処理（右ボタンはローカル機能なし）
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }
        WM_RBUTTONUP => {
            if handle_report_button_up(hwnd, lparam, 2) {
                return LRESULT(0);
            }
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }
        WM_MOUSEWHEEL => {
            let delta = (wparam.0 >> 16) as i16;
            // WM_MOUSEWHEEL の lparam はスクリーン座標 → クライアント座標へ変換
            let mut pt = POINT {
                x: (lparam.0 & 0xFFFF) as i16 as i32,
                y: ((lparam.0 >> 16) & 0xFFFF) as i16 as i32,
            };
            unsafe { let _ = ScreenToClient(hwnd, &mut pt); }
            let px = pt.x as i16;
            let py = pt.y as i16;

            // システム設定からノッチあたりのスクロール行数を取得
            let mut lines_per_notch: u32 = 3;
            unsafe {
                let _ = SystemParametersInfoW(
                    SPI_GETWHEELSCROLLLINES,
                    0,
                    Some(&mut lines_per_notch as *mut u32 as *mut _),
                    SYSTEM_PARAMETERS_INFO_UPDATE_FLAGS(0),
                );
            }

            if let Some(app) = get_app(hwnd) {
                let mut app = app.lock().unwrap();
                // 1. マウスモード: ホイールをボタン 64(上)/65(下) で 1 ノッチ 1 件報告
                if in_mouse_report_mode(&app, py) {
                    let notches = calc_scroll_lines(delta, 1);
                    if notches != 0 {
                        let button = if notches > 0 { 64 } else { 65 };
                        let count = notches.unsigned_abs() as usize;
                        let (row0, col0) = app.screen_to_grid(px as f32, py as f32);
                        let mods = mouse_modifier_bits(&get_modifiers());
                        let sgr = app.active().term.is_sgr_mouse();
                        for _ in 0..count {
                            let rep = MouseReport { button, mods, col0, row0, kind: MouseEventKind::Press };
                            if let Some(bytes) = encode_mouse_report(&rep, sgr) {
                                let _ = app.write_pty(&bytes);
                            }
                        }
                    }
                    return LRESULT(0);
                }
                // 2. alt-screen + alternate scroll(1007): ホイール→矢印キー（DECCKM 尊重）
                // 3. それ以外: ローカルのスクロールバック移動
                let lines = calc_scroll_lines(delta, lines_per_notch);
                if lines != 0 {
                    let idx = app.active_tab;
                    let tab = &mut app.tabs[idx];
                    if tab.term.is_alt_screen() && tab.term.is_alternate_scroll() {
                        let app_cursor = tab.term.is_app_cursor();
                        let keys = alt_screen_arrow_keys(lines, app_cursor);
                        let _ = tab.write_pty(&keys);
                    } else {
                        tab.term.scroll_display(alacritty_terminal::grid::Scroll::Delta(lines));
                        drop(app);
                        repaint(hwnd);
                        // スクロールでカーソルの画面 Y が動く → IME に再レイアウトを促す
                        notify_tsf_layout_change(hwnd);
                    }
                }
            }
            LRESULT(0)
        }
        WM_DROPFILES => {
            let hdrop = HDROP(wparam.0 as *mut core::ffi::c_void);
            let paths = unsafe { query_dropped_paths(hdrop) };
            unsafe { DragFinish(hdrop) };
            send_paths(hwnd, &paths);
            LRESULT(0)
        }
        WM_DEFERRED_PTY_WRITE => {
            send_deferred_pty_chunk(hwnd);
            LRESULT(0)
        }
        WM_TIMER if wparam.0 == TIMER_ID_FRAME => {
            // dirty が立っていれば再描画 + TSF通知を1回だけ実行（PTY出力を 60fps に合体）。
            // dirty クリアのためだけにロックするので、再描画は必ずロック解放後に行う。
            let needs_repaint = get_app(hwnd)
                .map(|app| std::mem::replace(&mut app.lock().unwrap().dirty, false))
                .unwrap_or(false);
            if needs_repaint {
                repaint(hwnd);
            }
            LRESULT(0)
        }
        WM_TAB_CLOSED => {
            let tab_id = wparam.0 as TabId;
            let app = get_app(hwnd);
            if let Some(app) = app {
                let mut app_lock = app.lock().unwrap();
                if let Some(index) = app_lock.find_tab_index(tab_id) {
                    let should_close = app_lock.close_tab(index);
                    drop(app_lock);
                    if should_close {
                        unsafe { let _ = DestroyWindow(hwnd); }
                    } else {
                        repaint(hwnd);
                    }
                }
            }
            LRESULT(0)
        }
        WM_TIMER if wparam.0 == TIMER_ID_DEFERRED_PTY => {
            unsafe {
                use windows::Win32::UI::WindowsAndMessaging::KillTimer;
                let _ = KillTimer(Some(hwnd), TIMER_ID_DEFERRED_PTY);
            }
            send_deferred_pty_chunk(hwnd);
            LRESULT(0)
        }
        WM_DESTROY => {
            save_geometry(hwnd);
            unsafe {
                let _ = KillTimer(Some(hwnd), TIMER_ID_FRAME);
                let ptr = GetWindowLongPtrW(hwnd, GWLP_USERDATA) as *mut Arc<Mutex<App>>;
                if !ptr.is_null() {
                    drop(Box::from_raw(ptr));
                    SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0);
                }
                PostQuitMessage(0);
            }
            LRESULT(0)
        }
        _ => unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) },
    }
}

fn get_app(hwnd: HWND) -> Option<Arc<Mutex<App>>> {
    let ptr = unsafe { GetWindowLongPtrW(hwnd, GWLP_USERDATA) } as *mut Arc<Mutex<App>>;
    if ptr.is_null() {
        return None;
    }
    let app = unsafe { &*ptr };
    Some(Arc::clone(app))
}

// --- タブ操作 ---

fn handle_tab_bar_click(hwnd: HWND, x: f32, y: f32) {
    let app = get_app(hwnd);
    let app = match app {
        Some(a) => a,
        None => return,
    };

    let hit = {
        let app_lock = app.lock().unwrap();
        if let Some(ref renderer) = app_lock.renderer {
            renderer.hit_test_tab_bar(x, y, app_lock.tab_count())
        } else {
            return;
        }
    };

    match hit {
        TabBarHitResult::Tab(index) => {
            let mut app_lock = app.lock().unwrap();
            app_lock.switch_tab(index);
            drop(app_lock);
            repaint(hwnd);
        }
        TabBarHitResult::CloseTab(index) => {
            close_tab_at(hwnd, index);
        }
        TabBarHitResult::NewTab => {
            show_new_tab_menu(hwnd);
        }
        TabBarHitResult::None => {}
    }
}

fn show_new_tab_menu(hwnd: HWND) {
    unsafe {
        let menu = match CreatePopupMenu() {
            Ok(m) => m,
            Err(_) => return,
        };

        // WSL ディストリ一覧を取得してサブメニュー化
        let distros = get_wsl_distros();
        if distros.is_empty() {
            // ディストリ取得できなかった場合はデフォルト WSL 1項目
            let wsl_text: Vec<u16> = "WSL\0".encode_utf16().collect();
            let _ = AppendMenuW(menu, MF_STRING, MENU_ID_WSL_DEFAULT as usize, windows::core::PCWSTR(wsl_text.as_ptr()));
        } else {
            let wsl_sub = match CreatePopupMenu() {
                Ok(m) => m,
                Err(_) => return,
            };
            // デフォルト WSL（ディストリ指定なし）
            let default_text: Vec<u16> = "デフォルト\0".encode_utf16().collect();
            let _ = AppendMenuW(wsl_sub, MF_STRING, MENU_ID_WSL_DEFAULT as usize, windows::core::PCWSTR(default_text.as_ptr()));
            let _ = AppendMenuW(wsl_sub, MF_SEPARATOR, 0, None);
            // 各ディストリ
            for (i, distro) in distros.iter().enumerate() {
                let text: Vec<u16> = format!("{distro}\0").encode_utf16().collect();
                let id = MENU_ID_WSL_DISTRO_BASE.saturating_add(i as u32);
                let _ = AppendMenuW(wsl_sub, MF_STRING, id as usize, windows::core::PCWSTR(text.as_ptr()));
            }
            let wsl_text: Vec<u16> = "WSL\0".encode_utf16().collect();
            let _ = AppendMenuW(menu, MF_POPUP, wsl_sub.0 as usize, windows::core::PCWSTR(wsl_text.as_ptr()));
        }

        let cmd_text: Vec<u16> = "CMD\0".encode_utf16().collect();
        let ps_text: Vec<u16> = "PowerShell\0".encode_utf16().collect();
        let _ = AppendMenuW(menu, MF_STRING, MENU_ID_CMD as usize, windows::core::PCWSTR(cmd_text.as_ptr()));
        let _ = AppendMenuW(menu, MF_STRING, MENU_ID_POWERSHELL as usize, windows::core::PCWSTR(ps_text.as_ptr()));

        let mut pt = POINT { x: 0, y: 0 };
        let _ = GetCursorPos(&mut pt);

        let result = TrackPopupMenu(
            menu,
            TPM_RETURNCMD | TPM_LEFTBUTTON,
            pt.x,
            pt.y,
            Some(0),
            hwnd,
            None,
        );

        let _ = DestroyMenu(menu);

        if result.as_bool() {
            let selected = result.0 as u32;
            let shell = match selected {
                MENU_ID_WSL_DEFAULT => ShellType::Wsl { distro: None },
                MENU_ID_CMD => ShellType::Cmd,
                MENU_ID_POWERSHELL => ShellType::PowerShell,
                id if id >= MENU_ID_WSL_DISTRO_BASE => {
                    let idx = (id - MENU_ID_WSL_DISTRO_BASE) as usize;
                    match distros.get(idx) {
                        Some(name) => ShellType::Wsl { distro: Some(name.clone()) },
                        None => return,
                    }
                }
                _ => return,
            };
            create_new_tab(hwnd, shell);
        }
    }
}

fn create_new_tab(hwnd: HWND, shell: ShellType) {
    let app = match get_app(hwnd) {
        Some(a) => a,
        None => return,
    };

    let (tab_id, read_handle, process_handle) = {
        let mut app_lock = app.lock().unwrap();
        let (cols, rows) = app_lock.grid_size();
        let tab_id = match app_lock.add_tab(shell, cols, rows) {
            Ok(id) => id,
            Err(e) => {
                eprintln!("[taaminalu] Failed to create tab: {}", e);
                return;
            }
        };
        let tab = app_lock.tabs.iter().find(|t| t.id == tab_id).unwrap();
        let read_handle = match tab.dup_output_read() {
            Ok(h) => h,
            Err(e) => {
                eprintln!("[taaminalu] Failed to dup read handle: {}", e);
                return;
            }
        };
        let process_handle = match tab.dup_process_handle() {
            Ok(h) => h,
            Err(e) => {
                eprintln!("[taaminalu] Failed to dup process handle: {}", e);
                return;
            }
        };
        (tab_id, read_handle, process_handle)
    };

    start_pty_reader(Arc::clone(&app), hwnd, read_handle, tab_id);
    start_process_watcher(hwnd, process_handle, tab_id);
    repaint(hwnd);
}

fn close_tab_at(hwnd: HWND, index: usize) {
    let app = match get_app(hwnd) {
        Some(a) => a,
        None => return,
    };
    let should_close = {
        let mut app_lock = app.lock().unwrap();
        app_lock.close_tab(index)
    };
    if should_close {
        unsafe { let _ = DestroyWindow(hwnd); }
    } else {
        repaint(hwnd);
    }
}

// --- ドラッグ&ドロップ ---

/// `HDROP` からドロップされた全ファイルの絶対パスを取り出す。
///
/// 呼び出し側で `DragFinish` すること。
unsafe fn query_dropped_paths(hdrop: HDROP) -> Vec<String> {
    // ifile = 0xFFFFFFFF はファイル数を返す
    let count = unsafe { DragQueryFileW(hdrop, u32::MAX, None) };
    // count は外部から来た値なので with_capacity で先に確保しない
    let mut paths = Vec::new();
    for i in 0..count {
        // 返るのは NUL 終端を含まない文字数。バッファに NUL 分の余裕がないと
        // DragQueryFileW は無警告で末尾を切り捨てるため +1 する。
        let len = unsafe { DragQueryFileW(hdrop, i, None) } as usize;
        if len == 0 {
            continue;
        }
        let mut buf = vec![0u16; len + 1];
        let copied = unsafe { DragQueryFileW(hdrop, i, Some(&mut buf)) } as usize;
        if copied == 0 || copied > len {
            continue;
        }
        paths.push(String::from_utf16_lossy(&buf[..copied]));
    }
    paths
}

/// ファイルパス群をアクティブタブのシェルに合わせて整形し、PTY に送る。
fn send_paths(hwnd: HWND, paths: &[String]) {
    if let Some(app) = get_app(hwnd) {
        let mut app = app.lock().unwrap();
        let text = format_dropped_paths(paths, &app.active().shell_type);
        if !text.is_empty() {
            app.scroll_to_bottom();
            let _ = app.write_pty(text.as_bytes());
        }
    }
}

// --- クリップボード ---

/// クリップボードの内容を貼り付ける。
///
/// テキストがあればテキストを、テキストが無く画像（スクリーンショット）があれば
/// 保存済みの最新スクリーンショットのパスを貼り付ける。
fn paste_from_clipboard(hwnd: HWND) {
    let mut image_only = false;
    unsafe {
        if OpenClipboard(Some(hwnd)).is_err() {
            return;
        }
        let handle = GetClipboardData(CF_UNICODETEXT.0 as u32);
        if let Ok(handle) = handle {
            let hglobal = HGLOBAL(handle.0);
            let ptr = GlobalLock(hglobal) as *const u16;
            if !ptr.is_null() {
                // GlobalSize でバッファサイズを取得し、上限を設定して null 終端スキャン
                let buf_bytes = GlobalSize(hglobal);
                let max_u16 = buf_bytes / 2;
                let mut len = 0;
                while len < max_u16 && *ptr.add(len) != 0 {
                    len += 1;
                }
                let slice = std::slice::from_raw_parts(ptr, len);
                if let Ok(text) = String::from_utf16(slice) {
                    let app = get_app(hwnd);
                    if let Some(app) = app {
                        let mut app = app.lock().unwrap();
                        app.scroll_to_bottom();
                        // Windows クリップボードは \r\n 改行。PTY には \r のみ送信する
                        let converted = text.replace("\r\n", "\r");
                        let _ = app.write_pty(converted.as_bytes());
                    }
                }
                let _ = GlobalUnlock(hglobal);
            }
        } else {
            // CF_DIB / CF_DIBV5 しか無くても CF_BITMAP は合成されるので、これ 1 つで判定できる
            image_only = IsClipboardFormatAvailable(CF_BITMAP.0 as u32).is_ok();
        }
        let _ = CloseClipboard();
    }
    // フォルダ走査はクリップボードを閉じてから行う（他アプリのクリップボード操作を待たせない）
    if image_only {
        paste_latest_screenshot(hwnd);
    }
}

/// 最新のスクリーンショットのパスを、ドラッグ&ドロップと同じ形式で貼り付ける。
fn paste_latest_screenshot(hwnd: HWND) {
    match crate::screenshot::latest_screenshot() {
        Ok(Some(path)) => send_paths(hwnd, &[path.to_string_lossy().into_owned()]),
        Ok(None) => {}
        Err(e) => eprintln!("[taaminalu] Failed to find latest screenshot: {}", e),
    }
}

// --- マウスレポート（VT マウストラッキング）エンコード ---

/// マウスレポートのイベント種別。
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum MouseEventKind {
    /// ボタン押下・ホイール（SGR 末尾 M、motion ビットなし）
    Press,
    /// ボタン離上（SGR 末尾 m、Normal ではボタンコード 3）
    Release,
    /// ドラッグ/移動（Cb に motion ビット 0x20 を加える。SGR 末尾 M）
    Motion,
}

/// マウスレポート 1 件分の情報。
pub struct MouseReport {
    /// ボタン基本コード（左=0, 中=1, 右=2, ボタン無しモーション=3, ホイール上=64, 下=65）。
    /// motion/release への変換は encode 側で行う。
    pub button: u8,
    /// 修飾ビット（Shift=4, Alt=8, Ctrl=16）。実運用では Shift バイパスにより Alt/Ctrl のみ。
    pub mods: u8,
    /// 0-indexed のビューポート相対セル座標。
    pub col0: usize,
    pub row0: usize,
    pub kind: MouseEventKind,
}

/// マウスレポートをエンコードする。
/// `sgr=true` で SGR(1006) 形式 `ESC[<Cb;Cx;Cy(M|m)`、false で Normal(X10) 形式 `ESC[M Cb Cx Cy`。
/// Normal は各値 +32、リリースはボタン識別不可でコード 3。座標 1-based で 223 超は None（Alacritty 準拠）。
pub fn encode_mouse_report(rep: &MouseReport, sgr: bool) -> Option<Vec<u8>> {
    let motion = rep.kind == MouseEventKind::Motion;
    let release = rep.kind == MouseEventKind::Release;

    // 生ボタンコード Cb（+32 オフセット前）。
    let mut cb = rep.button;
    if motion {
        cb = cb.saturating_add(32); // motion ビット
    }
    if release && !sgr {
        // Normal/legacy はどのボタンの離上も区別できずコード 3 で送る。
        cb = 3;
    }
    cb = cb.saturating_add(rep.mods);

    // 1-based 座標。
    let col1 = rep.col0.saturating_add(1);
    let row1 = rep.row0.saturating_add(1);

    if sgr {
        let final_ch = if release { 'm' } else { 'M' };
        Some(format!("\x1b[<{};{};{}{}", cb, col1, row1, final_ch).into_bytes())
    } else {
        // Normal は 1 バイトに +32 して収めるため座標上限 223(=255-32)。超過は破棄。
        if col1 > 223 || row1 > 223 {
            return None;
        }
        let cb_byte = 32u8.saturating_add(cb);
        let cx_byte = 32u8.saturating_add(col1 as u8);
        let cy_byte = 32u8.saturating_add(row1 as u8);
        Some(vec![0x1b, b'[', b'M', cb_byte, cx_byte, cy_byte])
    }
}

/// ホイールデルタからスクロール行数を計算
/// delta: WM_MOUSEWHEEL の上位ワード（正=上、負=下）
/// lines_per_notch: 1ノッチ (WHEEL_DELTA=120) あたりのスクロール行数
/// 戻り値: スクロール行数（正=上、負=下）。半ノッチ以下でも最低1行。
pub fn calc_scroll_lines(delta: i16, lines_per_notch: u32) -> i32 {
    const WHEEL_DELTA: i32 = 120;
    let raw = (delta as i32) * (lines_per_notch as i32) / WHEEL_DELTA;
    if raw == 0 {
        // 半ノッチ等の小さなデルタでも最低1行は返す
        if delta > 0 { 1 } else if delta < 0 { -1 } else { 0 }
    } else {
        raw
    }
}

/// ALT_SCREEN + alternate scroll(1007) 時に送信する矢印キーシーケンスを生成。
/// lines > 0: 上矢印を lines 回 / lines < 0: 下矢印を |lines| 回。
/// `app_cursor=true`（DECCKM 有効）のとき SS3 形式 `ESC O A/B`、false のとき CSI 形式 `ESC[A/B`。
pub fn alt_screen_arrow_keys(lines: i32, app_cursor: bool) -> Vec<u8> {
    let seq: &[u8] = if lines > 0 {
        if app_cursor { b"\x1bOA" } else { b"\x1b[A" }
    } else if lines < 0 {
        if app_cursor { b"\x1bOB" } else { b"\x1b[B" }
    } else {
        return Vec::new();
    };
    let count = lines.unsigned_abs() as usize;
    let mut result = Vec::with_capacity(seq.len() * count);
    for _ in 0..count {
        result.extend_from_slice(seq);
    }
    result
}

/// マウスレポートがこのイベントを消費すべき状況か判定する。
/// true のときローカルの選択/コピー/貼付/スクロールは行わず、マウスレポートを送る。
/// - マウスモード(1000/1002/1003)有効
/// - Shift 非押下（Shift はローカル選択へのバイパス）
/// - スクロールバック非表示（display_offset == 0）
/// - タブバー領域外（py がグリッド原点以下）
///
/// py はクライアント座標。
fn in_mouse_report_mode(app: &App, py: i16) -> bool {
    if !app.active().term.is_mouse_reporting() {
        return false;
    }
    if get_modifiers().shift {
        return false;
    }
    if app.active().term.display_offset() != 0 {
        return false;
    }
    let (_, grid_y) = app.grid_origin();
    (py as f32) >= grid_y
}

/// マウスレポートを 1 件、指定タブへ送信する。クライアント座標 (px, py) はグリッド内にクランプする
/// （キャプチャ中のウィンドウ外・タブバー上でも端のセルとして報告。WT/Alacritty と同じ）。
/// 報告したセル (row, col) を返す。
fn send_mouse_report(app: &mut App, tab_id: TabId, px: i16, py: i16, button: u8, kind: MouseEventKind) -> (usize, usize) {
    let (row0, col0) = app.screen_to_grid(px as f32, py as f32);
    let mods = mouse_modifier_bits(&get_modifiers());
    let rep = MouseReport { button, mods, col0, row0, kind };
    ignore_pty_write_error(app.report_mouse(tab_id, &rep));
    (row0, col0)
}

/// 押下を報告し、離上を対にするために記録する。呼び出し側は事前に in_mouse_report_mode を確認すること。
fn report_press(app: &mut App, px: i16, py: i16, button: u8) {
    let tab_id = app.active_tab_id();
    let cell = send_mouse_report(app, tab_id, px, py, button, MouseEventKind::Press);
    app.reported.press(button, tab_id, cell);
}

/// 押下を報告済みのボタンなら、Shift・タブバー上・ウィンドウ外でも離上を報告して true。
/// 押下を報告していなければ false（ローカル処理へ）。
fn report_release(app: &mut App, px: i16, py: i16, button: u8) -> bool {
    let Some(tab_id) = app.reported.release(button) else {
        return false;
    };
    send_mouse_report(app, tab_id, px, py, button, MouseEventKind::Release);
    app.last_report_cell = None; // ドラッグ終了
    true
}

/// 中/右ボタンの離上。報告したら true（false なら DefWindowProc へ）。
fn handle_report_button_up(hwnd: HWND, lparam: LPARAM, button: u8) -> bool {
    let px = (lparam.0 & 0xFFFF) as i16;
    let py = ((lparam.0 >> 16) & 0xFFFF) as i16;
    let reported = get_app(hwnd)
        .is_some_and(|app| report_release(&mut app.lock().unwrap(), px, py, button));
    release_capture_if_idle(hwnd);
    reported
}

/// 押下中のボタンが無ければマウスキャプチャを解放する。
/// 離上の報告後・App のロック解放後に呼ぶこと。ReleaseCapture は同期的に WM_CAPTURECHANGED を送り、
/// そのハンドラが App をロックして残りのボタンの離上を合成するため（先に呼ぶと二重報告・デッドロック）。
fn release_capture_if_idle(hwnd: HWND) {
    let idle = get_app(hwnd).is_none_or(|app| app.lock().unwrap().reported.is_empty());
    if idle {
        unsafe { let _ = ReleaseCapture(); }
    }
}

/// ウィンドウのフォーカス変化を記録し、フォーカス報告（ESC [ I / ESC [ O）を同期する
fn set_window_focus(hwnd: HWND, focused: bool) {
    if let Some(app) = get_app(hwnd) {
        let mut app = app.lock().unwrap();
        app.window_focused = focused;
        ignore_pty_write_error(app.sync_focus());
    }
}

/// PTY への書き込み失敗は PTY（子プロセス）の終了を意味する。PTY 読み取りスレッドが EOF を検出して
/// WM_TAB_CLOSED でタブを閉じるため、書き込み側では追加の処理をしない。
fn ignore_pty_write_error(result: std::io::Result<()>) {
    let _ = result;
}

#[cfg(test)]
mod tests {
    use super::*;

    // --- calc_scroll_lines ---

    #[test]
    fn test_1ノッチ上スクロールで3行() {
        assert_eq!(calc_scroll_lines(120, 3), 3);
    }

    #[test]
    fn test_1ノッチ下スクロールでマイナス3行() {
        assert_eq!(calc_scroll_lines(-120, 3), -3);
    }

    #[test]
    fn test_2ノッチ上スクロールで6行() {
        assert_eq!(calc_scroll_lines(240, 3), 6);
    }

    #[test]
    fn test_半ノッチでも最低1行() {
        // 高精度ホイール: delta=60 (WHEEL_DELTA の半分)
        let result = calc_scroll_lines(60, 3);
        assert!(result >= 1, "半ノッチでも最低1行スクロールすべき: got {result}");
    }

    #[test]
    fn test_半ノッチ下スクロールでも最低マイナス1行() {
        let result = calc_scroll_lines(-60, 3);
        assert!(result <= -1, "半ノッチ下スクロールでも最低-1行すべき: got {result}");
    }

    #[test]
    fn test_lines_per_notchが5のとき() {
        assert_eq!(calc_scroll_lines(120, 5), 5);
    }

    // --- alt_screen_arrow_keys ---

    #[test]
    fn test_上矢印キー3回_csi形式() {
        // DECCKM オフ: CSI 形式 ESC[A × 3
        let keys = alt_screen_arrow_keys(3, false);
        assert_eq!(keys, b"\x1b[A\x1b[A\x1b[A");
    }

    #[test]
    fn test_下矢印キー2回_csi形式() {
        let keys = alt_screen_arrow_keys(-2, false);
        assert_eq!(keys, b"\x1b[B\x1b[B");
    }

    #[test]
    fn test_decckm有効時はss3形式の矢印() {
        // DECCKM オン: SS3 形式 ESC O A / ESC O B
        assert_eq!(alt_screen_arrow_keys(2, true), b"\x1bOA\x1bOA");
        assert_eq!(alt_screen_arrow_keys(-1, true), b"\x1bOB");
    }

    #[test]
    fn test_0行なら空() {
        assert!(alt_screen_arrow_keys(0, false).is_empty());
        assert!(alt_screen_arrow_keys(0, true).is_empty());
    }

    // --- encode_mouse_report ---

    fn rep(button: u8, mods: u8, col0: usize, row0: usize, kind: MouseEventKind) -> MouseReport {
        MouseReport { button, mods, col0, row0, kind }
    }

    #[test]
    fn test_normal_左押下() {
        // Cb=0+32=0x20, Cx=1+32=0x21, Cy=1+32=0x21
        let bytes = encode_mouse_report(&rep(0, 0, 0, 0, MouseEventKind::Press), false);
        assert_eq!(bytes.as_deref(), Some(b"\x1b[M\x20\x21\x21".as_slice()));
    }

    #[test]
    fn test_normal_リリースはボタン3固定() {
        // どのボタンの離上も Cb=3+32=0x23
        let bytes = encode_mouse_report(&rep(0, 0, 0, 0, MouseEventKind::Release), false);
        assert_eq!(bytes.as_deref(), Some(b"\x1b[M\x23\x21\x21".as_slice()));
        let bytes_r = encode_mouse_report(&rep(2, 0, 0, 0, MouseEventKind::Release), false);
        assert_eq!(bytes_r.as_deref(), Some(b"\x1b[M\x23\x21\x21".as_slice()));
    }

    #[test]
    fn test_normal_修飾キー合成() {
        // Ctrl+左: Cb=0+16+32=0x30
        let ctrl = encode_mouse_report(&rep(0, 16, 0, 0, MouseEventKind::Press), false);
        assert_eq!(ctrl.as_deref(), Some(b"\x1b[M\x30\x21\x21".as_slice()));
        // Alt+左: Cb=0+8+32=0x28
        let alt = encode_mouse_report(&rep(0, 8, 0, 0, MouseEventKind::Press), false);
        assert_eq!(alt.as_deref(), Some(b"\x1b[M\x28\x21\x21".as_slice()));
    }

    #[test]
    fn test_normal_左ドラッグはmotionビット付き() {
        // 左ドラッグ @(col0=4,row0=2): Cb=0+32(motion)+32=0x40, Cx=5+32=0x25, Cy=3+32=0x23
        let bytes = encode_mouse_report(&rep(0, 0, 4, 2, MouseEventKind::Motion), false);
        assert_eq!(bytes.as_deref(), Some(b"\x1b[M\x40\x25\x23".as_slice()));
    }

    #[test]
    fn test_normal_ホイール上() {
        // ホイール上: Cb=64+32=0x60
        let bytes = encode_mouse_report(&rep(64, 0, 0, 0, MouseEventKind::Press), false);
        assert_eq!(bytes.as_deref(), Some(b"\x1b[M\x60\x21\x21".as_slice()));
    }

    #[test]
    fn test_normal_座標223超は破棄222は成功() {
        // col0=223 (=1-based 224) は上限223超 → None
        assert_eq!(encode_mouse_report(&rep(0, 0, 223, 0, MouseEventKind::Press), false), None);
        assert_eq!(encode_mouse_report(&rep(0, 0, 0, 223, MouseEventKind::Press), false), None);
        // col0=222 (=1-based 223, byte 255) は境界内 → Some
        let ok = encode_mouse_report(&rep(0, 0, 222, 0, MouseEventKind::Press), false);
        assert_eq!(ok.as_deref(), Some(b"\x1b[M\x20\xff\x21".as_slice()));
    }

    #[test]
    fn test_sgr_左押下と離上() {
        let press = encode_mouse_report(&rep(0, 0, 0, 0, MouseEventKind::Press), true);
        assert_eq!(press.as_deref(), Some(b"\x1b[<0;1;1M".as_slice()));
        // SGR の離上は末尾 m・実ボタン番号を保持
        let release = encode_mouse_report(&rep(0, 0, 0, 0, MouseEventKind::Release), true);
        assert_eq!(release.as_deref(), Some(b"\x1b[<0;1;1m".as_slice()));
        let release_r = encode_mouse_report(&rep(2, 0, 0, 0, MouseEventKind::Release), true);
        assert_eq!(release_r.as_deref(), Some(b"\x1b[<2;1;1m".as_slice()));
    }

    #[test]
    fn test_sgr_修飾とドラッグとホイール() {
        // Ctrl+左: Cb=16
        assert_eq!(
            encode_mouse_report(&rep(0, 16, 0, 0, MouseEventKind::Press), true).as_deref(),
            Some(b"\x1b[<16;1;1M".as_slice())
        );
        // 左ドラッグ @(4,2): Cb=0+32=32
        assert_eq!(
            encode_mouse_report(&rep(0, 0, 4, 2, MouseEventKind::Motion), true).as_deref(),
            Some(b"\x1b[<32;5;3M".as_slice())
        );
        // ホイール上: Cb=64、末尾 M
        assert_eq!(
            encode_mouse_report(&rep(64, 0, 0, 0, MouseEventKind::Press), true).as_deref(),
            Some(b"\x1b[<64;1;1M".as_slice())
        );
    }

    #[test]
    fn test_sgr_は223超でも破棄しない() {
        // SGR は 10進で上限なし
        let bytes = encode_mouse_report(&rep(0, 0, 300, 500, MouseEventKind::Press), true);
        assert_eq!(bytes.as_deref(), Some(b"\x1b[<0;301;501M".as_slice()));
    }

    #[test]
    fn test_ボタン無しモーションはコード35相当() {
        // 1003 のボタン無し移動: button=3, motion → Cb=3+32=35
        assert_eq!(
            encode_mouse_report(&rep(3, 0, 0, 0, MouseEventKind::Motion), true).as_deref(),
            Some(b"\x1b[<35;1;1M".as_slice())
        );
        // Normal では byte=32+35=0x43
        assert_eq!(
            encode_mouse_report(&rep(3, 0, 0, 0, MouseEventKind::Motion), false).as_deref(),
            Some(b"\x1b[M\x43\x21\x21".as_slice())
        );
    }
}
