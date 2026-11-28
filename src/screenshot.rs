//! 貼り付け用に、最新のスクリーンショットファイルを探す。
//!
//! Windows のスクリーンショットはクリップボードに画像を載せると同時に、
//! 「スクリーンショット」フォルダへ PNG として自動保存される。
//! クリップボードが画像のみのときは、その保存済みファイルのパスを貼り付ける。

use std::ffi::OsString;
use std::fs;
use std::io;
use std::os::windows::ffi::OsStringExt;
use std::path::{Path, PathBuf};
use std::time::SystemTime;

use windows::Win32::System::Com::CoTaskMemFree;
use windows::Win32::UI::Shell::{FOLDERID_Screenshots, KF_FLAG_DEFAULT, SHGetKnownFolderPath};

/// 「スクリーンショット」フォルダ内で最も新しい PNG ファイルを返す。
pub fn latest_screenshot() -> io::Result<Option<PathBuf>> {
    newest_png(&screenshots_dir()?)
}

/// 「スクリーンショット」既知フォルダのパス（ユーザーが移動していればその移動先）。
fn screenshots_dir() -> io::Result<PathBuf> {
    unsafe {
        let pwstr = SHGetKnownFolderPath(&FOLDERID_Screenshots, KF_FLAG_DEFAULT, None)?;
        if pwstr.is_null() {
            return Err(io::Error::other("SHGetKnownFolderPath returned null"));
        }
        // NUL 終端文字列。呼び出し側が CoTaskMemFree で解放する
        let path = PathBuf::from(OsString::from_wide(pwstr.as_wide()));
        CoTaskMemFree(Some(pwstr.as_ptr() as *const core::ffi::c_void));
        Ok(path)
    }
}

/// `dir` 直下で更新日時が最も新しい PNG ファイルを返す。無ければ `None`。
fn newest_png(dir: &Path) -> io::Result<Option<PathBuf>> {
    let mut newest: Option<(SystemTime, PathBuf)> = None;
    for entry in fs::read_dir(dir)? {
        let entry = entry?;
        let path = entry.path();
        if !path.extension().is_some_and(|e| e.eq_ignore_ascii_case("png")) {
            continue;
        }
        // Windows では列挙時に取得済みの情報を返すので、追加の I/O は発生しない
        let meta = entry.metadata()?;
        if !meta.is_file() {
            continue;
        }
        let modified = meta.modified()?;
        if newest.as_ref().is_none_or(|(t, _)| modified > *t) {
            newest = Some((modified, path));
        }
    }
    Ok(newest.map(|(_, path)| path))
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::fs::{self, File};
    use std::time::{Duration, SystemTime};

    /// テスト用の一時フォルダ。drop で中身ごと削除する。
    struct TestDir(PathBuf);

    impl TestDir {
        fn new(name: &str) -> Self {
            let dir = std::env::temp_dir()
                .join(format!("taaminalu-test-{}-{name}", std::process::id()));
            fs::create_dir_all(&dir).unwrap();
            Self(dir)
        }

        /// `secs_ago` 秒前を更新日時とするファイルを作る。
        fn file(&self, name: &str, secs_ago: u64) -> PathBuf {
            let path = self.0.join(name);
            let file = File::create(&path).unwrap();
            file.set_modified(SystemTime::now() - Duration::from_secs(secs_ago))
                .unwrap();
            path
        }
    }

    impl Drop for TestDir {
        fn drop(&mut self) {
            let _ = fs::remove_dir_all(&self.0);
        }
    }

    #[test]
    fn 更新日時が最も新しい_png_が選ばれる() {
        let dir = TestDir::new("newest");
        dir.file("スクリーンショット 2026-11-27 090000.png", 300);
        let newest = dir.file("スクリーンショット 2026-11-28 111643.png", 100);
        dir.file("スクリーンショット 2026-11-26 120000.png", 200);
        assert_eq!(newest_png(&dir.0).unwrap(), Some(newest));
    }

    #[test]
    fn png_以外のファイルとフォルダは対象外() {
        let dir = TestDir::new("filter");
        let png = dir.file("a.png", 300);
        // 既知フォルダには desktop.ini が置かれる
        dir.file("desktop.ini", 10);
        dir.file("memo.txt", 20);
        fs::create_dir(dir.0.join("folder.png")).unwrap();
        assert_eq!(newest_png(&dir.0).unwrap(), Some(png));
    }

    #[test]
    fn 拡張子の大文字小文字は区別しない() {
        let dir = TestDir::new("case");
        dir.file("old.png", 300);
        let upper = dir.file("NEW.PNG", 100);
        assert_eq!(newest_png(&dir.0).unwrap(), Some(upper));
    }

    #[test]
    fn png_が無ければ_none() {
        let dir = TestDir::new("empty");
        dir.file("desktop.ini", 10);
        assert_eq!(newest_png(&dir.0).unwrap(), None);
    }

    #[test]
    fn 存在しないフォルダはエラー() {
        let dir = TestDir::new("missing");
        let missing = dir.0.join("no-such-folder");
        assert_eq!(
            newest_png(&missing).unwrap_err().kind(),
            io::ErrorKind::NotFound
        );
    }
}
