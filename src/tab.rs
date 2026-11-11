use std::io;
use std::sync::atomic::{AtomicU32, Ordering};

use windows::Win32::Foundation::HANDLE;

use crate::pty::{Pty, ShellType};
use crate::term::TermWrapper;

pub type TabId = u32;

static NEXT_ID: AtomicU32 = AtomicU32::new(1);

fn next_tab_id() -> TabId {
    NEXT_ID.fetch_add(1, Ordering::Relaxed)
}

pub struct Tab {
    pub id: TabId,
    pub pty: Pty,
    pub term: TermWrapper,
    pub shell_type: ShellType,
    pub title: String,
    /// PTY への書き戻し待ちの端末応答（UI スレッドの flush_replies で送る）
    pending_replies: Vec<u8>,
}

impl Tab {
    pub fn new(cols: usize, rows: usize, shell: ShellType) -> io::Result<Self> {
        let pty = Pty::new(cols as u16, rows as u16, &shell)?;
        let term = TermWrapper::new(cols, rows);
        let title = shell.label();
        Ok(Self {
            id: next_tab_id(),
            pty,
            term,
            shell_type: shell,
            title,
            pending_replies: Vec::new(),
        })
    }

    pub fn dup_output_read(&self) -> io::Result<HANDLE> {
        self.pty.dup_output_read()
    }

    pub fn dup_process_handle(&self) -> io::Result<HANDLE> {
        self.pty.dup_process_handle()
    }

    /// PTY 出力をパースし、生じた端末応答を溜める。
    /// 応答が空から非空になった（書き戻しの依頼が必要）なら true。
    pub fn process_pty_output(&mut self, data: &[u8], cell_px: (u16, u16)) -> bool {
        let was_empty = self.pending_replies.is_empty();
        self.term.process(data);
        self.term.drain_replies(cell_px, &mut self.pending_replies);
        was_empty && !self.pending_replies.is_empty()
    }

    /// 溜まった端末応答を PTY に書き戻す
    pub fn flush_replies(&mut self) -> io::Result<()> {
        if self.pending_replies.is_empty() {
            return Ok(());
        }
        let result = self.pty.write(&self.pending_replies).map(|_| ());
        self.pending_replies.clear();
        result
    }

    pub fn write_pty(&self, data: &[u8]) -> io::Result<usize> {
        self.pty.write(data)
    }

    pub fn resize(&mut self, cols: usize, rows: usize) {
        self.term.resize(cols, rows);
        let _ = self.pty.resize(cols as u16, rows as u16);
    }
}
