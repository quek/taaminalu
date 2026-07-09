# alacritty_terminal フォークについて

これは crates.io の `alacritty_terminal 0.25.1` をそのままベンダリングし、
**1 箇所だけ変更**したものです。ルートの `Cargo.toml` の `[patch.crates-io]` で
この `vendor/alacritty_terminal` に差し替えています。

## 変更内容

`src/term/mod.rs` の `Handler::input()`:

```diff
-        let width = match c.width() {
+        let width = match c.width_cjk() {
             Some(width) => width,
             None => return,
         };
```

## 理由

alacritty_terminal はセル幅を `unicode_width::UnicodeWidthChar::width()` で決めている。
この関数は East Asian Width = **Ambiguous** な文字（①②③□△○☆※ 等）を **半角(1セル)** と判定する。
その結果 `WIDE_CHAR` フラグが立たず、taaminalu のレンダラ（フラグ駆動）が半角描画してしまう。

`width_cjk()` は同じ文字を **全角(2セル)** と判定する（CJK 環境の慣習）。
これに差し替えることで、Ambiguous 文字が全角で配置・描画される。
折り返し・spacer 配置・カーソル前進などの全角処理は alacritty のロジックがそのまま担う。

`width_cjk()` は unicode-width の `cjk` フィーチャ（デフォルト有効）で提供されるため、
Cargo.toml の変更は不要。

## crate 更新手順

`alacritty_terminal` を新しいバージョンに上げる場合:

1. crates.io の新バージョンを `vendor/alacritty_terminal/` に再コピー
2. `src/term/mod.rs` の `input()` にある `c.width()` を `c.width_cjk()` に再度変更
   （上記 diff を再適用）
3. `cargo test` で回帰テスト（term.rs の `test_east_asian_ambiguous...` 等）が通ることを確認
