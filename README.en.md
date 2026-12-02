# Decision algorithm for work schedule using OR-Tools

[日本語](README.md) | English

## Usage

1. **Load last month's duty schedule**
   Open last month's final duty schedule (Excel) with 「先月の当直表を読み込む」.
   The start date is set automatically to the day after the loaded period, and the duties of the last 10 days of the previous month are shown for reference.
   Set the number of duties for each doctor (仮当直回数) so that the total 「仮当直回数の合計」 at the top matches 「今月の当直回数」 (it turns red when they differ).
   Set closed days (休業日) and days with no duty needed (当直不要, a visiting doctor covers them) as needed.

2. **Save and distribute the request table**
   Save the request table for next month with 「現在の表をExcelで保存」.
   Put the saved file in a shared folder and ask each doctor to fill in their requests.
   Allowed entries are 「〇」 (want), 「×」 (unavailable), 「輪番」 (fixed rotation duty), and blank (either is fine).

3. **Load the filled-in request table**
   When everyone has filled it in, load it with 「当直希望表を読み込む」.

4. **Check the doctors allowed to work day and night on the same day (日当直)**
   From the 「昼夜連続勤務可」 button, select the doctors who want to work day and night in a row.

5. **Calculate the optimal schedule**
   Press 「最適解を計算する」. The result is shown in a separate window.
   Press 「保存」 to save the duty schedule to Excel.
   Use this file next month with 「先月の当直表を読み込む」.

If no solution is found, adjust the number of duties (仮当直回数) or other settings as needed, and calculate again.

You can try steps 2 onward with the sample files below.

## files
### dutyAssign.py
main code (OR-Tools CP-SAT solver)
### 20270104-20270131_input_sample.xlsx
Sample input: the duty request table (当直希望表) for 2027-01-04 to 2027-01-31, with the last 10 days of the previous month as reference.
Load it with 「当直希望表を読み込む」 in the app, then run 「最適解を計算する」.
In this sample, 医師13 and 医師19 are the doctors allowed to work day and night on the same day (連続当直可).
### 20270104-20270131_result_sample.xlsx
Sample output: the duty schedule calculated from the sample input.
It can also be loaded with 「先月の当直表を読み込む」 as previous-month data.

Both sample files are anonymized: all names are replaced with 医師01–医師19, and author information is removed from the file properties.

## Get started
To install dependencies of python, run the following commands:

```bash
$ python.exe ./install_packages.py
```

To install Electron and the JavaScript libraries (japanese-holidays, exceljs, tabulator-tables) listed in package.json:

```bash
$ npm.cmd install
```

To build, 

```bash
$ npm.cmd run build:py
$ npm.cmd run build
```

The installer is created as `dist/当直表作成 Setup <version>.exe`, and an unpacked version that runs without installing is created in `dist/win-unpacked/`.

### Adding files loaded at runtime

Only the files listed in `build.files` of package.json are packaged into the app.
If you add a file that the app loads at runtime (a new .js / .html / .css file, an image, or a library file under `node_modules`), add it to `build.files` as well.
Otherwise the packaged app fails to load it, while `npm.cmd start` keeps working because it reads files directly from the project folder.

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
  "new-file.js"                                  // <- add new files here
]
```

- `node_modules` is excluded as a whole (`!node_modules/**/*`) and only the files actually loaded are listed after it, so add a new library's file (e.g. its `dist/*.min.js`) explicitly.
- A library required from `main.js` (main process) needs its whole folder, like `node_modules/japanese-holidays/**/*`.
- `dutyAssign.exe` is not listed here; it is copied by `extraResources`.

To check after building:

```bash
# list the files packaged into the app
$ npx.cmd @electron/asar list "dist/win-unpacked/resources/app.asar"

# run the packaged app without installing and try the feature that uses the new file
$ "dist/win-unpacked/当直表作成.exe"
```

If the feature does not work only in the packaged app, compare the asar list with the files referenced in the HTML/JS (`<script src>`, `<link href>`, `require()`) and add the missing ones to `build.files`.

Required libraries:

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
ortools                   9.0.9048  # highly recommended to use this version!
packaging                 25.0
pandas                    2.3.3
pefile                    2023.2.7
pip                       25.2
protobuf                  3.20.3    # highly recommended to use this version!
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
