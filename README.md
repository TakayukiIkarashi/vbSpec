# vbSpec

VB6 のソースコードのコメントから、仕様書を自動で作ります。Excel への出力と、テキストファイルへの出力ができます。

<p align="center">
<a href="docs/img/cover.png"><img src="docs/img/cover.png" alt="vbSpec の表紙。プロジェクトファイルと出力先を選ぶ画面" width="100%"></a>
</p>

## 画面と出力

<table>
<tr>
<td width="50%" valign="top">
<a href="docs/img/main.png"><img src="docs/img/main.png" alt="vbSpec の起動画面。プロジェクトファイルの欄、出力先のチェック、詳細設定が並ぶ" width="100%"></a><br>
<b>指定して OK を押すだけ</b><br>VB のプロジェクトファイル（.vbp）と出力の形を選びます。
</td>
<td width="50%" valign="top">
<a href="docs/img/excel-cover.png"><img src="docs/img/excel-cover.png" alt="Excel の仕様書の表紙シート" width="100%"></a><br>
<b>Excel の仕様書（表紙）</b><br>タイトル、バージョン、実行ファイル名などを書き出します。
</td>
</tr>
<tr>
<td width="50%" valign="top">
<a href="docs/img/excel-funcs.png"><img src="docs/img/excel-funcs.png" alt="Excel の仕様書の関数一覧シート" width="100%"></a><br>
<b>Excel の仕様書（関数一覧）</b><br>関数ごとに、スコープ、パラメータ、戻り値、コメントを並べます。
</td>
<td width="50%" valign="top">
<a href="docs/img/text.png"><img src="docs/img/text.png" alt="テキストファイルに出力した仕様書の先頭部分" width="100%"></a><br>
<b>テキストの仕様書</b><br>同じ内容をテキストファイルにも出力できます。
</td>
</tr>
</table>

## 使い方

1. 仕様書を作成する VB プロジェクトファイル（.vbp）を指定します。
2. Excel 形式で出力するか、テキスト形式で出力するかを選びます。
3. 「OK」ボタンを押すと、指定したプロジェクトのコメントを読み込み、選んだ形式で仕様書を作ります。

## 詳細設定

| 設定 | 意味 |
|---|---|
| シングルクォーテーション(')が２つ以上続く行を読み飛ばす | 行のどこかに `''` がある行を仕様書に載せません。 |
| 関数上部のコメントは、その下の関数を説明している | 関数の上に書いたコメントを、その関数の説明として扱います。 |
| コメント行出力の開始位置は、ソースコードと同じにする | コメントの字下げを、ソースコードのまま出力します。 |
| 指定した vbp ファイルより上位のフォルダに存在するファイルは、共通ファイルであるとみなし、読み飛ばす | 共通モジュールを仕様書から外します。 |

## 要るもの

- Windows と VB6 のランタイム、`ComDlg32.OCX`
- Excel に出力するときは、Microsoft Excel と、`vbSpec.exe` と同じフォルダの `vbSpec.xlt`

<sub>画像は、`vbSpec.exe` で ODBCConnector のソースを読み込ませて撮った実際の画面と出力です。テキストの画像は、出力されたファイルの中身を表示したものです。画像を押すと大きく見られます。関数一覧の画像は、見出しが切れないように行の高さを広げて撮りました。</sub>
