# デザイン着せ替え

PowerPointやExcelの中身はそのままに、見た目だけを着せ替える無料ツールです。

**使う：https://smg241268-spec.github.io/kisekai-design/**

- スライド、文書、表、HTMLの見た目を、同じデザインにそろえます。
- スライドをInstagram用の画像やWebページに変えられます。
- 登録不要です。ファイルはどこにも送信されず、ブラウザの中だけで変換します。

## Officeの中で使う（Mac・試験版）

Excel・PowerPoint・Wordの「ホーム」に「着せ替える」ボタンを足せます。ターミナルに次の1行を貼り、3つのアプリを開き直してください。

```
for a in Excel Powerpoint Word; do d=~/Library/Containers/com.microsoft.$a/Data/Documents/wef; mkdir -p "$d" && curl -fsS https://smg241268-spec.github.io/kisekai-design/office/manifest.xml -o "$d/kisekae.xml" && echo "$a OK"; done
```

やめるときは、それぞれの `wef` フォルダにある `kisekae.xml` を消します。

変換はPythonをブラウザで動かして行います（[Pyodide](https://pyodide.org/)）。使っているソフトウェアとフォントは [LICENSES.txt](LICENSES.txt) を見てください。

つくった人：[Crevix Studio / ユア](https://smg241268-spec.github.io/crevix-studio/)
