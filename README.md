# OR-Tools を使った当直表作成アルゴリズム

日本語 | [English](README.en.md)

## 使い方

1. **先月の当直表を読み込む**
   「先月の当直表を読み込む」で、前月に決定した当直表（Excel）を開きます。
   開始日は読み込んだ期間の翌日に自動で設定され、前月末10日分の勤務実績が参考として表示されます。
   各医師の仮当直回数を設定し、画面上部の「仮当直回数の合計」が「今月の当直回数」と一致するようにします（一致しないと赤字になります）。
   必要に応じて、休業日、当直不要（応援医師あり）を設定します。

2. **希望表を保存して配布する**
   「現在の表をExcelで保存」で翌月の希望表を保存します。
   保存したファイルを共有フォルダに置き、各医師に希望を書き込んでもらいます。
   書き込めるのは「〇」（希望）、「×」（不可）、「輪番」、空白（どちらでもよい）です。

3. **当直希望表を読み込む**
   全員の書き込みが終わった希望表を、「当直希望表を読み込む」で読み込みます。

4. **昼夜連続勤務（日当直）を許可する医師をチェックする**
   「昼夜連続勤務可」のボタンから、日当直の連続を希望する医師を選びます。

5. **最適解を計算する**
   「最適解を計算する」を押すと、結果が別ウィンドウに表示されます。
   「保存」で当直表をExcelに保存できます。
   このファイルは、翌月に「先月の当直表を読み込む」で使います。

最適解が見つからない場合は、仮当直回数などを適宜調整して、もう一度計算してください。

サンプルファイル（下記）で手順2以降を試せます。

## ファイル
### dutyAssign.py
メインコード（OR-Tools CP-SAT ソルバー）
### 20270104-20270131_input_sample.xlsx
入力サンプル：2027-01-04〜2027-01-31 の当直希望表です。参考として前月末10日分の勤務実績も含みます。
アプリの「当直希望表を読み込む」で読み込み、「最適解を計算する」で計算します。
このサンプルでは、医師13と医師19が同じ日の昼夜連続勤務を許可された医師（連続当直可）です。
### 20270104-20270131_result_sample.xlsx
出力サンプル：入力サンプルから計算した当直表です。
「先月の当直表を読み込む」で、前月データとして読み込むこともできます。

どちらのサンプルも匿名化しています。氏名はすべて医師01〜医師19に置き換え、ファイルプロパティの作成者情報も削除しています。

## はじめに
Python の依存ライブラリをインストールするには、次のコマンドを実行します。

```bash
$ python.exe ./install_packages.py
```

package.json に記載された Electron と JavaScript ライブラリ（japanese-holidays、exceljs、tabulator-tables）をインストールするには、次のコマンドを実行します。

```bash
$ npm.cmd install
```

ビルドするには、次のコマンドを実行します。

```bash
$ npm.cmd run build:py
$ npm.cmd run build
```

インストーラーは `dist/当直表作成 Setup <version>.exe` として作成されます。インストールせずに実行できる展開版は `dist/win-unpacked/` に作成されます。

### 実行時に読み込むファイルを追加する場合

アプリにパッケージされるのは、package.json の `build.files` に記載されたファイルだけです。
アプリが実行時に読み込むファイル（新しい .js / .html / .css ファイル、画像、`node_modules` 内のライブラリファイルなど）を追加した場合は、`build.files` にも追加してください。
追加しないと、パッケージ版のアプリではそのファイルを読み込めません。一方、`npm.cmd start` はプロジェクトフォルダから直接ファイルを読むため、そのまま動いてしまいます。

```jsonc
"files": [
  "main.js",
  "preload.js",
  "renderer.js",
  "index.html",
  "result.html",
  "assets/**/*",
  "!node_modules/**/*",
  "node_modules/japanese-holidays/**/*",
  "node_modules/exceljs/dist/exceljs.min.js",
  "node_modules/tabulator-tables/dist/js/tabulator.min.js",
  "node_modules/tabulator-tables/dist/css/tabulator.min.css",
  "new-file.js"                                  // <- 新しいファイルはここに追加
]
```

- `node_modules` は全体を除外し（`!node_modules/**/*`）、実際に読み込むファイルだけをその後に列挙しています。新しいライブラリを使う場合は、そのファイル（例：`dist/*.min.js`）を明示的に追加してください。
- `main.js`（メインプロセス）から require するライブラリは、`node_modules/japanese-holidays/**/*` のようにフォルダごと必要です。
- `dutyAssign.exe` はここには記載しません。`extraResources` でコピーされます。

ビルド後の確認方法：

```bash
# アプリにパッケージされたファイルの一覧を表示
$ npx.cmd @electron/asar list "dist/win-unpacked/resources/app.asar"

# インストールせずにパッケージ版を起動し、新しいファイルを使う機能を試す
$ "dist/win-unpacked/当直表作成.exe"
```

パッケージ版でだけ機能が動かない場合は、asar の一覧と HTML/JS で参照しているファイル（`<script src>`、`<link href>`、`require()`）を比べ、足りないものを `build.files` に追加してください。

必要なライブラリ：

```bash
$ pip list
Package                   Version
------------------------- -----------
absl-py                   2.3.1
altgraph                  0.17.4
et_xmlfile                2.0.0
immutabledict             4.2.2
importlib_metadata        8.7.0
numpy                     2.0.2
openpyxl                  3.1.5
ortools                   9.0.9048  # このバージョンの使用を強く推奨
packaging                 25.0
pandas                    2.3.3
pefile                    2023.2.7
pip                       25.2
protobuf                  3.20.3    # このバージョンの使用を強く推奨
pyinstaller               6.16.0
pyinstaller-hooks-contrib 2025.9
python-dateutil           2.9.0.post0
pytz                      2025.2
pywin32-ctypes            0.2.3
setuptools                57.4.0
six                       1.17.0
typing_extensions         4.15.0
tzdata                    2025.2
zipp                      3.23.0

$ python --version
Python 3.9.7

$ node --version
v22.21.0

$ npm list
excel-paste-app@1.0.0
├── cross-env@7.0.3
├── dotenv@17.2.3
├── electron-builder@26.0.12
├── electron@28.3.3
└── npm-run-all@4.1.5
