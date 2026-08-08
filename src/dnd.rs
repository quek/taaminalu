//! ドラッグ&ドロップされたファイルパスを、シェルに合わせて整形する。
//!
//! Windows Terminal と同様にパス変換とクォートを行うが、
//! 変換スタイルはユーザー設定ではなくタブの `ShellType` から決める。

use crate::pty::ShellType;

/// cmd.exe でクォートが必要になる文字。
const CMD_SPECIAL: &[char] = &[
    ' ', '\t', '&', '|', '^', '<', '>', '(', ')', '%', '!', ',', ';', '=',
];

/// ドロップされた複数パスを PTY へ送る 1 本の文字列に整形する。
///
/// 各パスは半角スペースで区切り、末尾にもスペースを 1 個付ける
/// （連続ドロップやコマンド名の後に続けたときに自然になる）。改行は付けない。
pub fn format_dropped_paths(paths: &[String], shell: &ShellType) -> String {
    let mut out = String::new();
    for path in paths {
        if let Some(formatted) = format_path(path, shell) {
            out.push_str(&formatted);
            out.push(' ');
        }
    }
    out
}

/// 1 つのパスをシェルに合わせて変換・クォートする。制御文字のみのパスは `None`。
fn format_path(path: &str, shell: &ShellType) -> Option<String> {
    // 改行が混ざるとコマンドが即実行されてしまうため、制御文字は落とす
    let path: String = path.chars().filter(|c| !c.is_control()).collect();
    if path.is_empty() {
        return None;
    }
    Some(match shell {
        // 変換後のパスに何が入るか読めないので常時クォートする
        ShellType::Wsl { .. } => quote_posix(&to_wsl_path(&path)),
        ShellType::Cmd => quote_cmd(&path),
        // PowerShell は " 内で $ や ` が展開されるためシングルクォート一択
        ShellType::PowerShell => quote_single(&path, "''"),
    })
}

/// Windows パスを WSL 内のパスに変換する。
fn to_wsl_path(path: &str) -> String {
    let path = path.replace('\\', "/");
    if let Some(inner) = strip_wsl_unc_prefix(&path) {
        return inner.to_string();
    }
    // C:/foo/bar -> /mnt/c/foo/bar
    let bytes = path.as_bytes();
    if bytes.len() >= 2 && bytes[1] == b':' && bytes[0].is_ascii_alphabetic() {
        let drive = bytes[0].to_ascii_lowercase() as char;
        return format!("/mnt/{drive}{}", &path[2..]);
    }
    path
}

/// `//wsl.localhost/<distro>/foo` `//wsl$/<distro>/foo` から `/foo` を取り出す。
///
/// 区切りを `/` に置換済みのパスを受け取る。WSL 以外の UNC なら `None`。
fn strip_wsl_unc_prefix(path: &str) -> Option<&str> {
    const PREFIXES: [&str; 2] = ["//wsl.localhost/", "//wsl$/"];
    let lower = path.to_ascii_lowercase();
    let prefix = PREFIXES.iter().find(|p| lower.starts_with(*p))?;
    let distro_and_rest = &path[prefix.len()..];
    match distro_and_rest.find('/') {
        Some(idx) => Some(&distro_and_rest[idx..]),
        // ディストロ名だけ = WSL のルート
        None if !distro_and_rest.is_empty() => Some("/"),
        None => None,
    }
}

/// POSIX シェル向けに常時シングルクォートで囲む（内部の `'` は `'\''`）。
fn quote_posix(s: &str) -> String {
    quote_single(s, r"'\''")
}

/// シングルクォートで囲み、内部の `'` を `escaped` に置換する。
fn quote_single(s: &str, escaped: &str) -> String {
    let mut out = String::with_capacity(s.len() + 2);
    out.push('\'');
    for c in s.chars() {
        if c == '\'' {
            out.push_str(escaped);
        } else {
            out.push(c);
        }
    }
    out.push('\'');
    out
}

/// cmd.exe 向け。特殊文字を含むときだけダブルクォートで囲む。
fn quote_cmd(s: &str) -> String {
    if s.contains(CMD_SPECIAL) {
        format!("\"{s}\"")
    } else {
        s.to_string()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn wsl() -> ShellType {
        ShellType::Wsl { distro: None }
    }

    fn fmt(path: &str, shell: &ShellType) -> String {
        format_path(path, shell).unwrap()
    }

    #[test]
    fn wsl_はドライブパスを_mnt_に変換して常時シングルクォートする() {
        let cases = [
            (r"F:\dev\a.png", "'/mnt/f/dev/a.png'"),
            (r"C:\foo bar\a.png", "'/mnt/c/foo bar/a.png'"),
            (r"C:\", "'/mnt/c/'"),
            // DragQueryFileW は大文字を返すが、小文字ドライブレターも受ける
            (r"c:\dev\a.png", "'/mnt/c/dev/a.png'"),
        ];
        for (input, expected) in cases {
            assert_eq!(fmt(input, &wsl()), expected, "input={input:?}");
        }
    }

    #[test]
    fn wsl_は_unc_パスからディストロ名を剥がす() {
        let cases = [
            (
                r"\\wsl.localhost\debian20240514\home\ancient\a.png",
                "'/home/ancient/a.png'",
            ),
            (r"\\wsl$\Ubuntu\home\x\a.png", "'/home/x/a.png'"),
            // ディストロのルートそのもの
            (r"\\wsl.localhost\Ubuntu", "'/'"),
            // WSL 以外の UNC はそのまま（区切りだけ / になる）
            (r"\\server\share\a.png", "'//server/share/a.png'"),
        ];
        for (input, expected) in cases {
            assert_eq!(fmt(input, &wsl()), expected, "input={input:?}");
        }
    }

    #[test]
    fn wsl_はシングルクォートを_posix_流にエスケープする() {
        assert_eq!(fmt(r"C:\it's\a.png", &wsl()), r"'/mnt/c/it'\''s/a.png'");
    }

    #[test]
    fn cmd_は変換せず特殊文字を含むときだけダブルクォートする() {
        let cases = [
            (r"F:\dev\a.png", r"F:\dev\a.png"),
            (r"C:\foo bar\a.png", r#""C:\foo bar\a.png""#),
            (r"C:\a&b\c.png", r#""C:\a&b\c.png""#),
            (r"C:\100%\c.png", r#""C:\100%\c.png""#),
        ];
        for (input, expected) in cases {
            assert_eq!(fmt(input, &ShellType::Cmd), expected, "input={input:?}");
        }
    }

    #[test]
    fn powershell_は変換せず常時シングルクォートしクォートを二重化する() {
        let cases = [
            (r"F:\dev\a.png", r"'F:\dev\a.png'"),
            // $ や ` の展開を防ぐためシングルクォートは必須
            (r"C:\$env\a.png", r"'C:\$env\a.png'"),
            (r"C:\it's\a.png", r"'C:\it''s\a.png'"),
        ];
        for (input, expected) in cases {
            assert_eq!(
                fmt(input, &ShellType::PowerShell),
                expected,
                "input={input:?}"
            );
        }
    }

    #[test]
    fn 制御文字は除去される() {
        assert_eq!(fmt("C:\\a\r\nb\\c.png", &ShellType::Cmd), r"C:\ab\c.png");
        assert_eq!(format_path("\r\n", &ShellType::Cmd), None);
    }

    #[test]
    fn 複数パスはスペース区切りで末尾にもスペースが付く() {
        let paths = vec![r"C:\a.png".to_string(), r"C:\b c.png".to_string()];
        assert_eq!(
            format_dropped_paths(&paths, &ShellType::Cmd),
            "C:\\a.png \"C:\\b c.png\" "
        );
        assert_eq!(
            format_dropped_paths(&paths, &wsl()),
            "'/mnt/c/a.png' '/mnt/c/b c.png' "
        );
    }

    #[test]
    fn 空のドロップは空文字列を返す() {
        assert_eq!(format_dropped_paths(&[], &wsl()), "");
        assert_eq!(
            format_dropped_paths(&["\r\n".to_string()], &wsl()),
            "",
            "制御文字だけのパスは送らない"
        );
    }
}
