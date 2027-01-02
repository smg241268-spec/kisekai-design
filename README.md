# デザイン着せ替え

チェックを入れるだけで、Excel・PowerPoint・Wordを好きなデザインに変えられる無料アプリです。

**使う：https://smg241268-spec.github.io/kisekai-design/**

- 中身はそのままに、見た目だけを変えます。本文が残っているかを毎回照合します。
- Excelの表から、PowerPoint・Word・SNS用の画像・Webページを作れます。
- 作ったデザインは名前を付けて残せます。
- 登録不要です。ファイルはどこにも送信されず、ブラウザの中だけで変換します。

変換はPythonをブラウザで動かして行います（[Pyodide](https://pyodide.org/)）。使っているソフトウェアとフォントは [LICENSES.txt](LICENSES.txt) を見てください。

`office/` は、Officeの「ホーム」にボタンを足す試験版です。Macで入れた場合は、`~/Library/Containers/com.microsoft.Excel`（Powerpoint、Wordも同様）の `Data/Documents/wef` にある `kisekae.xml` を消すと外れます。

つくった人：[Crevix Studio / ユア](https://smg241268-spec.github.io/crevix-studio/)

Microsoft、Excel、PowerPoint、Wordは、米国Microsoft Corporationの商標です。このアプリは同社の製品ではありません。
