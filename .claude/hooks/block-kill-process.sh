#!/usr/bin/env bash
# PreToolUse hook: 起動中プロセス（特に taaminalu.exe）を kill するコマンドを禁止する。
#
# 経緯: ユーザー要望「動いているプロセスを絶対に殺すな / hook で禁止しろ」。
# cargo build --release が exe ロックで失敗しても、プロセスを kill して回避してはいけない。
# 再ビルドが必要ならユーザーにアプリを閉じてもらう。
#
# 対象ツール: Bash / PowerShell（settings.local.json の matcher で指定）
# 入力: stdin に PreToolUse の JSON（.tool_input.command にコマンド文字列）
# 出力: kill コマンドを検出したら permissionDecision=deny の JSON を返す。
#       検出しなければ何も出力しない（=許可）。

input=$(cat)

# kill 系コマンドのパターン:
#   taskkill              - Windows のプロセス強制終了（taaminalu.exe を落とす主経路）
#   stop-process/stop-job - PowerShell の Stop-Process / Stop-Job
#   pkill / killall       - Unix のプロセス名指定 kill
#   spps                  - PowerShell Stop-Process のエイリアス
#   kill <signal|pid>     - kill -9 / kill 1234 / kill %1 / kill $PID / kill -TERM
#   | kill                - パイプで kill / Stop-Process エイリアスへ渡す形
pattern='taskkill|stop-process|stop-job|\bpkill\b|\bkillall\b|\bspps\b|kill[[:space:]]+-?[0-9%$]|kill[[:space:]]+-[a-z]|\|[[:space:]]*kill\b'

if printf '%s' "$input" | grep -Eiq "$pattern"; then
  printf '{"hookSpecificOutput":{"hookEventName":"PreToolUse","permissionDecision":"deny","permissionDecisionReason":"プロセスを kill するコマンドは禁止です（起動中の taaminalu.exe を保護）。再ビルドが必要ならユーザーにアプリを閉じてもらってください。"}}'
fi
