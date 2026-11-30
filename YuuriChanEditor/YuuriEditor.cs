// ゆうりちゃんエディタ — Windows 標準の .NET Framework だけで動く表計算エディタ
// ビルド: build.bat を実行 (csc.exe / C# 5 でコンパイルできる書き方にしています)
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;
using System.IO.Compression;
using System.Xml;

namespace YuuriEditor
{
    // ---------------------------------------------------------------- 表示の言語 (日本語 / 英語)
    static class L
    {
        public static bool En;
        static readonly Dictionary<string, string> D = new Dictionary<string, string> {
            { "    合計: ", "    Sum: " },
            { "    平均: ", "    Average: " },
            { "  入力のあるセル\t\t", "  Non-empty cells\t\t" },
            { "  入力のある行\t\t", "  Non-empty rows\t\t" },
            { "  文字数 (空白を除く)\t", "  Characters (no spaces)\t" },
            { "  文字数\t\t\t", "  Characters\t\t\t" },
            { " - ショートカット一覧", " - Keyboard shortcuts" },
            { " - マクロ", " - Macro" },
            { " - 使える関数", " - Functions" },
            { " - 文字数カウント", " - Character count" },
            { " 1.0\n\nCSV / TSV を編集できる表計算エディタです。\n数式はそのまま CSV に保存されます。", " 1.0\n\nA spreadsheet-style editor for CSV / TSV files and source code.\nFormulas are saved as they are in CSV." },
            { " で指定してください。", "." },
            { " に入ります", "" },
            { " の使い方", " - How to use" },
            { " は ", " has " },
            { " への変更を保存しますか?", " has unsaved changes. Save them?" },
            { " まで指定できます。\nこの設定は保存され、次回からの新規シートにも使われます。", " columns.\nThis setting is saved and also used for new sheets." },
            { " を Excel 形式で保存しました (色・罫線・フォント・数式も含みます)", " saved as an Excel workbook (colors, borders, fonts and formulas included)" },
            { " を保存しました (", " saved (" },
            { " を開きました (", " opened (" },
            { " を開きました (Excel ブック, ", " opened (Excel workbook, " },
            { " 個のセルを置換しました", " cells replaced" },
            { " 列", " columns" },
            { " 列)", " columns)" },
            { " 列) より小さくはできません。", " columns)." },
            { " 列で", " column: sorted " },
            { " 列まで)", " columns)" },
            { " 列を", " columns " },
            { " 列を貼り付けました", " columns pasted" },
            { " 列を超える部分は読み込んでいません", " columns is the limit; the rest was not loaded" },
            { " 操作)。Alt+F8 で実行、Alt+F11 で編集できます", " actions). Run it with Alt+F8 or edit it with Alt+F11" },
            { " 行", " rows" },
            { " 行 × ", " rows × " },
            { " 行)", ")" },
            { " 行。最初のシートだけを読み込みます)", " rows; only the first sheet is loaded)" },
            { " 行あり、設定されている上限の ", " rows, more than the row limit of " },
            { " 行を", " rows " },
            { " 行を超えています。\n\n", ".\n\n" },
            { "$A$1 のような絶対参照も使えます。", "Absolute references such as $A$1 are supported." },
            { ", コードとして A 列に表示", ", shown as code in column A" },
            { "100% に戻す", "Reset to 100%" },
            { "Alt+=  (Alt+Shift+-)\tオート SUM\n", "Alt+=  (Alt+Shift+-)\tAutoSum\n" },
            { "Alt+F8 / Alt+F11\tマクロの実行 / 編集\n", "Alt+F8 / Alt+F11\tRun / edit macros\n" },
            { "BackSpace\t内容を消して編集開始\n", "BackSpace\tClear the cell and start editing\n" },
            { "CSV UTF-8 BOM付き (*.csv)|*.csv|CSV Shift_JIS (*.csv)|*.csv|TSV タブ区切り UTF-8 (*.tsv)|*.tsv|コード / テキスト そのまま (*.*)|*.*|Excel ブック (*.xlsx)|*.xlsx", "CSV UTF-8 with BOM (*.csv)|*.csv|CSV Shift_JIS (*.csv)|*.csv|TSV tab-separated UTF-8 (*.tsv)|*.tsv|Code / text as is (*.*)|*.*|Excel workbook (*.xlsx)|*.xlsx" },
            { "Ctrl++ / Ctrl+-\t行 (列全体を選択中は列) の挿入 / 削除\n", "Ctrl++ / Ctrl+-\tInsert / delete rows (columns when whole columns are selected)\n" },
            { "Ctrl+;  /  Ctrl+:\t今日の日付 / 現在の時刻\n", "Ctrl+;  /  Ctrl+:\tToday's date / current time\n" },
            { "Ctrl+A\tすべて選択\n", "Ctrl+A\tSelect all\n" },
            { "Ctrl+B / Ctrl+I / Ctrl+U\t太字 / 斜体 / 下線\n\n", "Ctrl+B / Ctrl+I / Ctrl+U\tBold / italic / underline\n\n" },
            { "Ctrl+C / X / V\tコピー / 切り取り / 貼り付け\n", "Ctrl+C / X / V\tCopy / cut / paste\n" },
            { "Ctrl+D / Ctrl+R\t下 / 右方向へコピー\n", "Ctrl+D / Ctrl+R\tFill down / right\n" },
            { "Ctrl+Enter\t入力中の内容を選択範囲すべてに入力\n", "Ctrl+Enter\tEnter the same value in every selected cell\n" },
            { "Ctrl+F / Ctrl+H\t検索と置換\n", "Ctrl+F / Ctrl+H\tFind and replace\n" },
            { "Ctrl+Home / Ctrl+End\t先頭 / データの最後のセルへ\n", "Ctrl+Home / Ctrl+End\tGo to the first / last data cell\n" },
            { "Ctrl+N / O / S / F12\t新規 / 開く / 保存 / 名前を付けて保存\n", "Ctrl+N / O / S / F12\tNew / open / save / save as\n" },
            { "Ctrl+Shift+V\t値のみ貼り付け\n", "Ctrl+Shift+V\tPaste values only\n" },
            { "Ctrl+Shift+矢印\tデータの端まで選択\n", "Ctrl+Shift+Arrow\tSelect to the edge of the data\n" },
            { "Ctrl+Space / Shift+Space\t列全体 / 行全体を選択\n", "Ctrl+Space / Shift+Space\tSelect the whole column / row\n" },
            { "Ctrl+W\t閉じる\n", "Ctrl+W\tClose\n" },
            { "Ctrl+Z / Ctrl+Y\t元に戻す / やり直し\n", "Ctrl+Z / Ctrl+Y\tUndo / redo\n" },
            { "Ctrl+` (Ctrl+Shift+@)\t数式の表示切り替え\n", "Ctrl+` (Ctrl+Shift+@)\tShow formulas\n" },
            { "Ctrl+ホイール / Ctrl+Alt+テンキー +-\t拡大 / 縮小\n", "Ctrl+Wheel / Ctrl+Alt+Numpad +-\tZoom in / out\n" },
            { "Ctrl+ホイール上", "Ctrl+Wheel up" },
            { "Ctrl+ホイール下", "Ctrl+Wheel down" },
            { "Ctrl+矢印\tデータの端へ移動\n", "Ctrl+Arrow\tMove to the edge of the data\n" },
            { "Delete\tクリア\n", "Delete\tClear\n" },
            { "Excel 形式で保存できませんでした。\n", "Could not save as an Excel workbook.\n" },
            { "F1\t使える関数", "F1\tFunctions" },
            { "F2\tセルを編集\n", "F2\tEdit the cell\n" },
            { "F3 / Shift+F3\t次を検索 / 前を検索\n", "F3 / Shift+F3\tFind next / previous\n" },
            { "F4 (数式の編集中)\t$ の付け方を切り替え\n", "F4 (while editing a formula)\tToggle $ references\n" },
            { "F5 / Ctrl+G\tセル番地を指定してジャンプ\n", "F5 / Ctrl+G\tGo to a cell address\n" },
            { "F5: カーソルのある Sub を実行 / Ctrl+S: 保存", "F5: run the Sub at the cursor / Ctrl+S: save" },
            { "F9\t再計算\n", "F9\tRecalculate\n" },
            { "SetBorder に指定できるのは all / outline / thick / top / bottom / left / right / none です", "SetBorder accepts all / outline / thick / top / bottom / left / right / none" },
            { "Shift+Enter / Shift+Tab\t上 / 左へ移動\n\n", "Shift+Enter / Shift+Tab\tMove up / left\n\n" },
            { "UTF-8 BOM付き", "UTF-8 with BOM" },
            { "▶ 実行 (F5)", "▶ Run (F5)" },
            { "● マクロ記録中 - ", "● Recording macro - " },
            { "、列は最大 ", " rows and " },
            { "「", "\"" },
            { "「Macro", "Recorded as \"Macro" },
            { "」が見つかりません (引数のない Sub にしてください)", "\" was not found (it must be a Sub with no arguments)" },
            { "」として記録しました (", "\" (" },
            { "」は見つかりません", "\" was not found" },
            { "」を実行しました (", "\" ran (" },
            { "」を実行しました (Ctrl+Z でまとめて元に戻せます)", "\" ran (Ctrl+Z undoes all of its changes)" },
            { "【その他】\n", "[Other]\n" },
            { "【シート全体】\n", "[Whole sheet]\n" },
            { "【移動と選択】\n", "[Move and select]\n" },
            { "【編集】\n", "[Edit]\n" },
            { "【選択範囲 ", "[Selection " },
            { "】\n", "]\n" },
            { "すべて置換", "Replace all" },
            { "その他の色...", "More colors..." },
            { "に並べ替えました (", " (rows " },
            { "に連続データを入れました (", " filled with a series (" },
            { "やり直し(&R)", "&Redo" },
            { "やり直す操作はありません", "Nothing to redo" },
            { "ゆうりちゃんエディタ", "Yuuri-chan Editor" },
            { "オレンジ", "Orange" },
            { "キャンセル", "Cancel" },
            { "クリア", "Clear" },
            { "クリア(&L)", "C&lear" },
            { "クリップボードを使用できませんでした", "Could not use the clipboard" },
            { "コピー", "Copy" },
            { "コピー (Ctrl+C)", "Copy (Ctrl+C)" },
            { "コピー(&C)", "&Copy" },
            { "コピーしました", "copied" },
            { "コードを自動で色分け (HTML / Python / C)", "Color code automatically (HTML / Python / C)" },
            { "ショートカット一覧", "Keyboard shortcuts" },
            { "シートが見つかりません: ", "Sheet not found: " },
            { "シートの大きさ: ", "Sheet size: " },
            { "セルを塗りつぶす (▼ で色を選択)", "Fill the cells (▼ to pick a color)" },
            { "セル番地が正しくありません (例: B12)", "Invalid cell address (e.g. B12)" },
            { "セル番地が正しくありません: ", "Invalid cell address: " },
            { "セル番地を指定して移動 (F5)", "Go to a cell address (F5)" },
            { "セル範囲がシートの外です (", "The range is outside the sheet (up to " },
            { "ダークモード (黒い画面)", "Dark mode (black screen)" },
            { "ダークモード (黒い画面) の切り替え", "Toggle dark mode (black screen)" },
            { "ダークモードにしました", "Dark mode on" },
            { "データ(&D)", "&Data" },
            { "データが入っている範囲 (", "The sheet cannot be smaller than the range that contains data (" },
            { "データの個数: ", "Count: " },
            { "ドラッグした先まで連続データを入れます (Esc で取り消し、Ctrl を押しながら離すとコピー / 連番を切り替え)", "Drag to fill a series (Esc to cancel; hold Ctrl when releasing to switch between copy and series)" },
            { "バージョン情報", "About" },
            { "ファイル(&F)", "&File" },
            { "ファイルを開けませんでした。\n", "Could not open the file.\n" },
            { "フォント (選択範囲に適用)", "Font (applies to the selection)" },
            { "ヘルプ(&H)", "&Help" },
            { "マクロ(&M)", "&Macro" },
            { "マクロ「", "Macro \"" },
            { "マクロの実行", "Run macro" },
            { "マクロの実行(&M)...", "&Run macro..." },
            { "マクロの編集", "Edit macros" },
            { "マクロの編集(&E)...", "&Edit macros..." },
            { "マクロの記録 開始/終了(&R)", "Start / stop &recording" },
            { "マクロの記録を開始しました。終了するには マクロ → マクロの記録 開始/終了 をもう一度選びます", "Recording started. To stop, choose Macro → Start / stop recording again" },
            { "マクロの記録中は実行できません", "Macros cannot run while recording" },
            { "マクロをコンパイルできませんでした: ", "Could not compile the macro: " },
            { "マクロを保存できませんでした: ", "Could not save the macros: " },
            { "上書き保存 (Ctrl+S)", "Save (Ctrl+S)" },
            { "上書き保存(&S)", "&Save" },
            { "上罫線", "Top border" },
            { "下方向へコピー(&D)", "Fill &down" },
            { "下線 (Ctrl+U)", "Underline (Ctrl+U)" },
            { "下罫線", "Bottom border" },
            { "並べ替えるデータがありません", "No data to sort" },
            { "今回だけ上限を超えて開きますか?\n(上限は 行と列 → 行数の上限と列数の設定 で変更できます)", "Open it anyway this time?\n(You can change the limit in Rows and columns → Row limit and columns)" },
            { "使い方", "How to use" },
            { "使い方(&H)", "&How to use" },
            { "使い方を表示する", "Show the guide" },
            { "使える関数", "Functions" },
            { "保存 (Ctrl+S)", "Save (Ctrl+S)" },
            { "保存しました", "Saved" },
            { "保存できませんでした。\n", "Could not save.\n" },
            { "元に戻す(&U)", "&Undo" },
            { "元に戻す操作はありません", "Nothing to undo" },
            { "先頭に戻って検索しました", "Search wrapped to the top" },
            { "先頭行を固定", "Freeze top row" },
            { "先頭行を固定 / 解除", "Freeze / unfreeze top row" },
            { "先頭行を見出しとして扱う", "Treat first row as header" },
            { "再計算しました", "Recalculated" },
            { "切り取り", "Cut" },
            { "切り取り (Ctrl+X)", "Cut (Ctrl+X)" },
            { "切り取り(&T)", "Cu&t" },
            { "切り取りました", "cut" },
            { "列はこれ以上増やせません (最大 ", "No more columns can be added (max " },
            { "列を 10 列追加", "Add 10 columns" },
            { "列を削除", "Delete columns" },
            { "列を挿入", "Insert columns" },
            { "列幅を自動調整", "AutoFit column width" },
            { "列数 (横)", "Columns" },
            { "列数は 1 ～ ", "The column count must be between 1 and " },
            { "削除しました", "deleted" },
            { "前を検索 (Shift+F3)", "Find previous (Shift+F3)" },
            { "古い Excel 形式 (.xls) は開けません。\nExcel で .xlsx 形式に保存し直してから開いてください。", "The old Excel format (.xls) cannot be opened.\nSave it as .xlsx in Excel first." },
            { "右方向へコピー(&I)", "Fill r&ight" },
            { "右罫線", "Right border" },
            { "合計する数値が上にも左にもありません", "No numbers above or to the left to sum" },
            { "名前を付けて保存(&A)...", "Save &As..." },
            { "塗りつぶし", "Fill" },
            { "塗りつぶしなし", "No fill" },
            { "外枠", "Outline" },
            { "大文字と小文字を区別する", "Match case" },
            { "太い外枠", "Thick outline" },
            { "太字 (Ctrl+B)", "Bold (Ctrl+B)" },
            { "実行", "Run" },
            { "実行できる Sub がありません。  例:  Sub Test()  ...  End Sub", "No Sub to run.  Example:  Sub Test()  ...  End Sub" },
            { "実行できるマクロがありません。\nマクロ → マクロの編集 で Sub を書くか、マクロの記録を使ってください。", "There are no macros to run.\nWrite a Sub in Macro → Edit macros, or record one." },
            { "実行時エラー: ", "Runtime error: " },
            { "左罫線", "Left border" },
            { "戻る (元に戻す) (Ctrl+Z)", "Back (undo) (Ctrl+Z)" },
            { "拡大", "Zoom in" },
            { "拡大 (Ctrl+ホイール上)", "Zoom in (Ctrl+Wheel up)" },
            { "挿入しました", "inserted" },
            { "数値: ROUND ROUNDUP ROUNDDOWN INT ABS SQRT POWER MOD PI\n", "Math: ROUND ROUNDUP ROUNDDOWN INT ABS SQRT POWER MOD PI\n" },
            { "数式のセルは、計算結果として表示されている文字を数えます。", "For formula cells, the displayed result is counted." },
            { "数式は = で始めます。例: =SUM(B2:B10)*1.1\n\n", "Formulas start with =. Example: =SUM(B2:B10)*1.1\n\n" },
            { "数式を表示しています (もう一度押すと結果表示に戻ります)", "Showing formulas (press again to show results)" },
            { "文字に色を付ける (▼ で色を選択)", "Font color (▼ to pick a color)" },
            { "文字サイズ (選択範囲に適用)", "Font size (applies to the selection)" },
            { "文字サイズは 1 ～ 400 の数値で指定してください", "Font size must be a number from 1 to 400" },
            { "文字列: LEN LEFT RIGHT MID UPPER LOWER TRIM CONCAT SUBSTITUTE FIND VALUE\n", "Text: LEN LEFT RIGHT MID UPPER LOWER TRIM CONCAT SUBSTITUTE FIND VALUE\n" },
            { "文字数: ", "Characters: " },
            { "文字数カウント...", "Character count..." },
            { "文字色", "Font color" },
            { "斜体 (Ctrl+I)", "Italic (Ctrl+I)" },
            { "新規作成 (Ctrl+N)", "New (Ctrl+N)" },
            { "新規作成(&N)", "&New" },
            { "既定は 65,536 行 × 256 列 (A～IV) です。\n行は最大 ", "The default is 65,536 rows × 256 columns (A–IV).\nYou can set up to " },
            { "既定値に戻す", "Restore defaults" },
            { "昇順", "ascending" },
            { "昇順で並べ替え", "Sort ascending" },
            { "書式クリア", "Clear formats" },
            { "書式ファイルを保存できませんでした。\n", "Could not save the format file.\n" },
            { "末尾に戻って検索しました", "Search wrapped to the bottom" },
            { "条件: IF AND OR NOT IFERROR\n", "Logic: IF AND OR NOT IFERROR\n" },
            { "枠なし", "No border" },
            { "枠線の表示 / 非表示 (押し込まれている間は非表示)", "Show / hide gridlines (hidden while pressed)" },
            { "枠線を表示", "Show gridlines" },
            { "枠線を表示しました", "Gridlines shown" },
            { "枠線を非表示にしました (罫線はそのまま表示されます)", "Gridlines hidden (cell borders stay visible)" },
            { "格子", "All borders" },
            { "検索: VLOOKUP\n日付: TODAY NOW\n\n", "Lookup: VLOOKUP\nDate: TODAY NOW\n\n" },
            { "検索する文字列", "Find what" },
            { "検索と置換", "Find and replace" },
            { "検索と置換 (Ctrl+F)", "Find and replace (Ctrl+F)" },
            { "検索と置換(&F)...", "&Find and replace..." },
            { "次を検索", "Find next" },
            { "次を検索 (F3)", "Find next (F3)" },
            { "演算子: + - * / ^ %  &(連結)  = <> < > <= >=\n", "Operators: + - * / ^ %  &(join)  = <> < > <= >=\n" },
            { "灰色", "Gray" },
            { "無題", "Untitled" },
            { "無題.csv", "Untitled.csv" },
            { "無題.txt", "Untitled.txt" },
            { "白", "White" },
            { "紫", "Purple" },
            { "終了(&X)", "E&xit" },
            { "緑", "Green" },
            { "編集", "Edit" },
            { "編集(&E)", "&Edit" },
            { "縮小", "Zoom out" },
            { "縮小 (Ctrl+ホイール下)", "Zoom out (Ctrl+Wheel down)" },
            { "罫線", "Borders" },
            { "置換", "Replace" },
            { "置換後の文字列", "Replace with" },
            { "自動 (黒)", "Automatic (black)" },
            { "茶", "Brown" },
            { "薄いオレンジ", "Light orange" },
            { "薄い灰色", "Light gray" },
            { "薄い紫", "Light purple" },
            { "薄い緑", "Light green" },
            { "薄い赤", "Light red" },
            { "薄い青", "Light blue" },
            { "薄い黄", "Light yellow" },
            { "行と列(&R)", "&Rows and columns" },
            { "行を削除", "Delete rows" },
            { "行を挿入", "Insert rows" },
            { "行数の上限 (縦)", "Row limit" },
            { "行数の上限と列数の設定", "Row limit and columns" },
            { "行数の上限と列数の設定...", "Row limit and columns..." },
            { "行数の上限は 1 ～ ", "The row limit must be between 1 and " },
            { "表 / コード / テキスト|*.csv;*.tsv;*.tab;*.txt;*.xlsx;*.xlsm;*.html;*.htm;*.py;*.c;*.h;*.cpp;*.js;*.css|Excel ブック (*.xlsx)|*.xlsx;*.xlsm|すべてのファイル|*.*", "Sheets / code / text|*.csv;*.tsv;*.tab;*.txt;*.xlsx;*.xlsm;*.html;*.htm;*.py;*.c;*.h;*.cpp;*.js;*.css|Excel workbook (*.xlsx)|*.xlsx;*.xlsm|All files|*.*" },
            { "表示", "Zoom" },
            { "表示(&V)", "&View" },
            { "表示倍率: ", "Zoom: " },
            { "表示倍率を選ぶ (Ctrl+マウスホイールでも変えられます)", "Choose zoom (Ctrl+mouse wheel also works)" },
            { "記録された操作はありませんでした", "No actions were recorded" },
            { "設定を保存できませんでした: ", "Could not save settings: " },
            { "貼り付け", "Paste" },
            { "貼り付け (Ctrl+V)", "Paste (Ctrl+V)" },
            { "貼り付け(&P)", "&Paste" },
            { "赤", "Red" },
            { "通常の表示に戻しました", "Back to normal view" },
            { "連続データの入力を取り消しました", "Fill cancelled" },
            { "進む (やり直し) (Ctrl+Y)", "Forward (redo) (Ctrl+Y)" },
            { "選択範囲に枠線を引く", "Draw borders on the selection" },
            { "選択範囲の色・太字・斜体・下線・罫線を消す", "Remove colors, bold, italic, underline and borders from the selection" },
            { "閉じる", "Close" },
            { "開く (Ctrl+O)", "Open (Ctrl+O)" },
            { "開く(&O)...", "&Open..." },
            { "降順", "descending" },
            { "降順で並べ替え", "Sort descending" },
            { "隣の列にデータがないため、ダブルクリックでは伸ばせません。■ を下へドラッグしてください", "The next column has no data, so double-click cannot fill. Drag the ■ down instead" },
            { "隣の列のデータがこの行で終わっているため、伸ばす先がありません", "The next column ends at this row, so there is nothing to fill" },
            { "集計: SUM AVERAGE MIN MAX MEDIAN PRODUCT COUNT COUNTA COUNTIF SUMIF\n", "Aggregate: SUM AVERAGE MIN MAX MEDIAN PRODUCT COUNT COUNTA COUNTIF SUMIF\n" },
            { "離すと ", "Release to fill " },
            { "青", "Blue" },
            { "黄", "Yellow" },
            { "黒", "Black" },
            { "＋", "+" },
            { "－", "−" },
            { "？ ヘルプ", "? Help" },
            { " のテーブル「", ": table \"" },
            { " 行 / 削除 ", " rows / deleted " },
            { " 行 / 追加 ", " rows / added " },
            { ".bak」としてコピーしておきます。\n", ".bak\" before writing.\n" },
            { "1 行目の列名と A 列の rowid は編集できません", "Column names in row 1 and rowids in column A cannot be edited" },
            { "1 行目の列名は編集できません", "Column names in row 1 cannot be edited" },
            { "A 列の rowid が数値ではありません: ", "A rowid in column A is not a number: " },
            { "A 列の rowid が重複しています: ", "A rowid in column A is duplicated: " },
            { "DB に保存", "Save to DB" },
            { "SQLite のデータベースではないため開けません。", "This file is not an SQLite database and cannot be opened." },
            { "\nよろしいですか?", "\nContinue?" },
            { "※ テーブルの列より右にある内容は書き込まれません。\n", "Note: cells to the right of the table columns are not written.\n" },
            { "、rowid のないテーブルのため表示のみ", ", read-only because the table has no rowid" },
            { "、ビューのため表示のみ", ", read-only because it is a view" },
            { "。Ctrl+S でデータベースに保存", ". Ctrl+S saves to the database" },
            { "」に書き込みます。\n\n", "\" will be updated.\n\n" },
            { "」を開きました (", "\" opened (" },
            { "この Windows には SQLite (winsqlite3.dll) が入っていないため、データベースを開けません。\nWindows 10 以降が必要です。", "This Windows does not include SQLite (winsqlite3.dll), so databases cannot be opened.\nWindows 10 or later is required." },
            { "このテーブルは表示のみのため、データベースには保存できません。\n(ビューや rowid のないテーブルは編集に対応していません)\n\nF12 (名前を付けて保存) で CSV や Excel に書き出せます。", "This table is read-only, so it cannot be saved to the database.\n(Views and tables without a rowid cannot be edited.)\n\nUse F12 (Save As) to export it to CSV or Excel." },
            { "このデータベースには、表示できるテーブルがありません。", "This database has no tables to show." },
            { "テーブル:", "Table:" },
            { "データベース (.db) のファイルを、CSV などで上書きすることはできません。\n別の名前で保存してください。", "A database (.db) file cannot be overwritten with CSV or other formats.\nSave under a different name." },
            { "データベースに書き込みました (", "Written to the database (" },
            { "データベースに書き込む変更はありません", "No changes to write to the database" },
            { "データベースに書き込めませんでした。データベースは変更されていません。\n", "Could not write to the database. The database was not changed.\n" },
            { "データベースを開けませんでした。\n", "Could not open the database.\n" },
            { "列が多すぎるため開けません (最大 ", "Too many columns to open (max " },
            { "変更をデータベースに書き込む (Ctrl+S)", "Write the changes to the database (Ctrl+S)" },
            { "数式がエラーのため書き込めません: ", "Cannot write a formula that returns an error: " },
            { "更新 ", "updated " },
            { "書き込む前に、元のファイルを「", "The original file is copied to \"" },
            { "編集するテーブルを選ぶ", "Choose the table to edit" },
            { "表 / コード / テキスト / データベース|*.csv;*.tsv;*.tab;*.txt;*.xlsx;*.xlsm;*.db;*.sqlite;*.sqlite3;*.db3;*.html;*.htm;*.py;*.c;*.h;*.cpp;*.js;*.css|データベース (*.db;*.sqlite;*.sqlite3;*.db3)|*.db;*.sqlite;*.sqlite3;*.db3|Excel ブック (*.xlsx)|*.xlsx;*.xlsm|すべてのファイル|*.*", "Sheets / code / text / databases|*.csv;*.tsv;*.tab;*.txt;*.xlsx;*.xlsm;*.db;*.sqlite;*.sqlite3;*.db3;*.html;*.htm;*.py;*.c;*.h;*.cpp;*.js;*.css|Databases (*.db;*.sqlite;*.sqlite3;*.db3)|*.db;*.sqlite;*.sqlite3;*.db3|Excel workbook (*.xlsx)|*.xlsx;*.xlsm|All files|*.*" },
            { " には ", " has " },
            { " 個)。開く表を選んでください。", " editable). Choose the table to open." },
            { " 個の表があります (編集できるもの ", " tables (" },
            { " 行 / 全 ", " of " },
            { "」の中身 (先頭 ", "\" contents (first " },
            { "テーブル", "Table" },
            { "テーブル (表示のみ)", "Table (read-only)" },
            { "ビュー (表示のみ)", "View (read-only)" },
            { "一致する表がありません", "No matching tables" },
            { "中身を読み込めませんでした: ", "Could not read the contents: " },
            { "列", "Columns" },
            { "種類", "Type" },
            { "絞り込み:", "Filter:" },
            { "行数", "Rows" },
            { "表の一覧 (行数・列・先頭の行) から選んで開く", "Choose a table from the list (rows, columns, first rows) and open it" },
            { "表の名前", "Table name" },
            { "表を選ぶ...", "Choose table..." },
            { "表を選んで開く", "Choose a table to open" },
            { "開く", "Open" },
            { " 列を選択", " column selected" },
            { " 列を選択 (", " columns selected (" },
            { "列見出しをドラッグ\t複数の列を選択 (Shift+クリックでも可)\n", "Drag column headers\tSelect several columns (Shift+click also works)\n" },
            { "～", "–" },
        };
        // 日本語の文字列を、英語表示のときは英語にして返す (訳がなければ日本語のまま)
        public static string T(string ja)
        {
            if (!En) return ja;
            string en;
            return D.TryGetValue(ja, out en) ? en : ja;
        }
    }

    // ---------------------------------------------------------------- SQLite (Windows 10 / 11 に入っている winsqlite3.dll を使う)
    static class Sqlite
    {
        const string Dll = "winsqlite3.dll";
        public const int ROW = 100, DONE = 101;
        [DllImport(Dll, CallingConvention = CallingConvention.StdCall)] public static extern int sqlite3_open_v2(byte[] filename, out IntPtr db, int flags, IntPtr vfs);
        [DllImport(Dll, CallingConvention = CallingConvention.StdCall)] public static extern int sqlite3_close_v2(IntPtr db);
        [DllImport(Dll, CallingConvention = CallingConvention.StdCall)] public static extern int sqlite3_busy_timeout(IntPtr db, int ms);
        [DllImport(Dll, CallingConvention = CallingConvention.StdCall)] public static extern IntPtr sqlite3_errmsg16(IntPtr db);
        [DllImport(Dll, CallingConvention = CallingConvention.StdCall)] public static extern int sqlite3_prepare16_v2(IntPtr db, [MarshalAs(UnmanagedType.LPWStr)] string sql, int nBytes, out IntPtr stmt, IntPtr tail);
        [DllImport(Dll, CallingConvention = CallingConvention.StdCall)] public static extern int sqlite3_step(IntPtr stmt);
        [DllImport(Dll, CallingConvention = CallingConvention.StdCall)] public static extern int sqlite3_finalize(IntPtr stmt);
        [DllImport(Dll, CallingConvention = CallingConvention.StdCall)] public static extern int sqlite3_column_count(IntPtr stmt);
        [DllImport(Dll, CallingConvention = CallingConvention.StdCall)] public static extern IntPtr sqlite3_column_name16(IntPtr stmt, int i);
        [DllImport(Dll, CallingConvention = CallingConvention.StdCall)] public static extern int sqlite3_column_type(IntPtr stmt, int i);
        [DllImport(Dll, CallingConvention = CallingConvention.StdCall)] public static extern long sqlite3_column_int64(IntPtr stmt, int i);
        [DllImport(Dll, CallingConvention = CallingConvention.StdCall)] public static extern double sqlite3_column_double(IntPtr stmt, int i);
        [DllImport(Dll, CallingConvention = CallingConvention.StdCall)] public static extern IntPtr sqlite3_column_text16(IntPtr stmt, int i);
        [DllImport(Dll, CallingConvention = CallingConvention.StdCall)] public static extern int sqlite3_column_bytes16(IntPtr stmt, int i);
        [DllImport(Dll, CallingConvention = CallingConvention.StdCall)] public static extern int sqlite3_column_bytes(IntPtr stmt, int i);
        [DllImport(Dll, CallingConvention = CallingConvention.StdCall)] public static extern int sqlite3_bind_int64(IntPtr stmt, int i, long v);
        [DllImport(Dll, CallingConvention = CallingConvention.StdCall)] public static extern int sqlite3_bind_double(IntPtr stmt, int i, double v);
        [DllImport(Dll, CallingConvention = CallingConvention.StdCall)] public static extern int sqlite3_bind_null(IntPtr stmt, int i);
        [DllImport(Dll, CallingConvention = CallingConvention.StdCall)] public static extern int sqlite3_bind_text16(IntPtr stmt, int i, [MarshalAs(UnmanagedType.LPWStr)] string v, int nBytes, IntPtr destructor);
    }
    class DbBlob { public int Length; }
    class SqliteDb : IDisposable
    {
        IntPtr h;
        public SqliteDb(string file, bool write)
        {
            int rc = Sqlite.sqlite3_open_v2(Encoding.UTF8.GetBytes(file + "\0"), out h, write ? 2 : 1, IntPtr.Zero);
            if (rc != 0)
            {
                string m = h != IntPtr.Zero ? Error() : "SQLite error " + rc;
                Dispose();
                throw new IOException(m);
            }
            Sqlite.sqlite3_busy_timeout(h, 3000);
        }
        string Error() { return Marshal.PtrToStringUni(Sqlite.sqlite3_errmsg16(h)); }
        IntPtr Prepare(string sql, object[] args)
        {
            IntPtr st;
            if (Sqlite.sqlite3_prepare16_v2(h, sql, -1, out st, IntPtr.Zero) != 0) throw new IOException(Error());
            for (int i = 0; args != null && i < args.Length; i++)
            {
                object a = args[i];
                int rc;
                if (a == null) rc = Sqlite.sqlite3_bind_null(st, i + 1);
                else if (a is long) rc = Sqlite.sqlite3_bind_int64(st, i + 1, (long)a);
                else if (a is double) rc = Sqlite.sqlite3_bind_double(st, i + 1, (double)a);
                else rc = Sqlite.sqlite3_bind_text16(st, i + 1, Convert.ToString(a, CultureInfo.InvariantCulture), -1, new IntPtr(-1));
                if (rc != 0) { Sqlite.sqlite3_finalize(st); throw new IOException(Error()); }
            }
            return st;
        }
        // 1 行ずつ object[] (long / double / string / DbBlob / null) で返す
        public List<object[]> Query(string sql, out string[] names, params object[] args)
        {
            IntPtr st = Prepare(sql, args);
            List<object[]> rows = new List<object[]>();
            try
            {
                int n = Sqlite.sqlite3_column_count(st);
                names = new string[n];
                for (int i = 0; i < n; i++) names[i] = Marshal.PtrToStringUni(Sqlite.sqlite3_column_name16(st, i));
                while (true)
                {
                    int rc = Sqlite.sqlite3_step(st);
                    if (rc == Sqlite.DONE) break;
                    if (rc != Sqlite.ROW) throw new IOException(Error());
                    object[] r = new object[n];
                    for (int i = 0; i < n; i++)
                    {
                        switch (Sqlite.sqlite3_column_type(st, i))
                        {
                            case 1: r[i] = Sqlite.sqlite3_column_int64(st, i); break;
                            case 2: r[i] = Sqlite.sqlite3_column_double(st, i); break;
                            case 3:
                                {
                                    IntPtr t = Sqlite.sqlite3_column_text16(st, i);
                                    r[i] = Marshal.PtrToStringUni(t, Sqlite.sqlite3_column_bytes16(st, i) / 2);
                                    break;
                                }
                            case 4: { DbBlob b = new DbBlob(); b.Length = Sqlite.sqlite3_column_bytes(st, i); r[i] = b; break; }
                            default: r[i] = null; break;
                        }
                    }
                    rows.Add(r);
                }
            }
            finally { Sqlite.sqlite3_finalize(st); }
            return rows;
        }
        public void Exec(string sql, params object[] args)
        {
            IntPtr st = Prepare(sql, args);
            try
            {
                int rc;
                while ((rc = Sqlite.sqlite3_step(st)) == Sqlite.ROW) { }
                if (rc != Sqlite.DONE) throw new IOException(Error());
            }
            finally { Sqlite.sqlite3_finalize(st); }
        }
        public void Dispose() { if (h != IntPtr.Zero) { Sqlite.sqlite3_close_v2(h); h = IntPtr.Zero; } }
    }

    class Err
    {
        public string Code;
        public Err(string c) { Code = c; }
        public override string ToString() { return Code; }
        public static readonly Err Div0 = new Err("#DIV/0!"), Value = new Err("#VALUE!"), Name = new Err("#NAME?"),
            Ref = new Err("#REF!"), Circ = new Err("#CIRC!"), Syntax = new Err("#ERROR!"), NA = new Err("#N/A"), Num = new Err("#NUM!");
    }
    class RangeVal { public int R1, C1, R2, C2; }
    class FormulaException : Exception { public Err E; public FormulaException(Err e) { E = e; } }
    class ArgException : Exception { public Err E; public ArgException(Err e) { E = e; } }

    // ---------------------------------------------------------------- シート
    class Sheet
    {
        public Dictionary<long, string> Cells = new Dictionary<long, string>();
        Dictionary<long, object> cache = new Dictionary<long, object>();
        HashSet<long> visiting = new HashSet<long>();
        int depth, usedR = -2, usedC = -2;
        static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

        public static long Key(int r, int c) { return ((long)r << 20) | (uint)c; }
        public static int KeyR(long k) { return (int)(k >> 20); }
        public static int KeyC(long k) { return (int)(k & 0xFFFFF); }
        public static bool IsFormula(string s) { return s != null && s.Length > 1 && s[0] == '='; }

        public string Raw(int r, int c) { string s; return Cells.TryGetValue(Key(r, c), out s) ? s : null; }
        public void SetRaw(int r, int c, string s)
        {
            if (string.IsNullOrEmpty(s)) Cells.Remove(Key(r, c)); else Cells[Key(r, c)] = s;
            Invalidate();
        }
        public void Invalidate() { cache.Clear(); usedR = -2; }
        public void Used(out int r, out int c)
        {
            if (usedR == -2)
            {
                usedR = -1; usedC = -1;
                foreach (long k in Cells.Keys) { if (KeyR(k) > usedR) usedR = KeyR(k); if (KeyC(k) > usedC) usedC = KeyC(k); }
            }
            r = usedR; c = usedC;
        }

        public object Eval(int r, int c)
        {
            long k = Key(r, c); object v;
            if (cache.TryGetValue(k, out v)) return v;
            string raw;
            if (!Cells.TryGetValue(k, out raw)) return null;
            if (IsFormula(raw))
            {
                if (visiting.Contains(k) || depth > 4000) return Err.Circ;
                visiting.Add(k); depth++;
                try { v = new Parser(this, raw).Run(); }
                catch (FormulaException ex) { v = ex.E; }
                catch (ArgException ex) { v = ex.E; }
                catch (Exception) { v = Err.Syntax; }
                finally { visiting.Remove(k); depth--; }
            }
            else v = Literal(raw);
            cache[k] = v;
            return v;
        }
        public static object Literal(string raw)
        {
            if (raw.Length > 0 && raw[0] == '\'') return raw.Substring(1);
            double d;
            if (TryNum(raw, out d)) return d;
            if (string.Equals(raw, "TRUE", StringComparison.OrdinalIgnoreCase)) return true;
            if (string.Equals(raw, "FALSE", StringComparison.OrdinalIgnoreCase)) return false;
            return raw;
        }
        public static bool TryNum(string s, out double d)
        {
            d = 0;
            if (s == null) return false;
            s = s.Trim();
            if (s.Length == 0) return false;
            char ch = s[0];
            if (!(char.IsDigit(ch) || ch == '.' || ch == '-' || ch == '+')) return false;
            bool pct = s.EndsWith("%", StringComparison.Ordinal);
            if (pct) s = s.Substring(0, s.Length - 1);
            if (!double.TryParse(s, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint | NumberStyles.AllowExponent, Inv, out d)) return false;
            if (double.IsInfinity(d) || double.IsNaN(d)) return false;
            if (pct) d /= 100;
            return true;
        }
        public static bool Num(object v, out double d)
        {
            d = 0;
            if (v == null) return true;
            if (v is double) { d = (double)v; return true; }
            if (v is bool) { d = (bool)v ? 1 : 0; return true; }
            string s = v as string;
            return s != null && TryNum(s, out d);
        }
        public static string FormatNum(double d)
        {
            if (double.IsNaN(d) || double.IsInfinity(d)) return "#NUM!";
            if (d == Math.Floor(d) && Math.Abs(d) < 1e15) return d.ToString("0", Inv);
            return d.ToString("G15", Inv);
        }
        public static string Fmt(object v)
        {
            if (v == null) return "";
            if (v is double) return FormatNum((double)v);
            if (v is bool) return (bool)v ? "TRUE" : "FALSE";
            return v.ToString();
        }
        public string Display(int r, int c)
        {
            string raw = Raw(r, c);
            if (raw == null) return "";
            if (IsFormula(raw)) return Fmt(Eval(r, c));
            if (raw[0] == '\'') return raw.Substring(1);
            return raw;
        }
        public static string ColName(int c)
        {
            string s = ""; c++;
            while (c > 0) { c--; s = (char)('A' + c % 26) + s; c /= 26; }
            return s;
        }
    }

    // ---------------------------------------------------------------- セル参照の書き換え
    delegate bool RefFn(ref int r, ref int c, bool absR, bool absC, int role);
    static class Refs
    {
        static readonly Regex Rx = new Regex(@"^(\$?)([A-Za-z]{1,3})(\$?)([0-9]{1,7})$");
        public static bool TryParse(string tok, out int r, out int c, out bool absR, out bool absC)
        {
            r = c = 0; absR = absC = false;
            Match m = Rx.Match(tok);
            if (!m.Success) return false;
            absC = m.Groups[1].Length > 0; absR = m.Groups[3].Length > 0;
            int n = 0;
            foreach (char ch in m.Groups[2].Value.ToUpperInvariant()) n = n * 26 + (ch - 'A' + 1);
            c = n - 1;
            r = int.Parse(m.Groups[4].Value) - 1;
            return r >= 0 && r < 1048576 && c < 16384;
        }
        static bool IsIdent(char ch) { return char.IsLetterOrDigit(ch) || ch == '$' || ch == '_' || ch == '.'; }
        // role: 0=単独 1=範囲の始点 2=範囲の終点
        public static string Transform(string f, RefFn fn)
        {
            StringBuilder sb = new StringBuilder();
            int i = 0, n = f.Length;
            while (i < n)
            {
                char ch = f[i];
                if (ch == '"')
                {
                    int j = i + 1;
                    while (j < n) { if (f[j] == '"') { if (j + 1 < n && f[j + 1] == '"') j += 2; else break; } else j++; }
                    j = Math.Min(n, j + 1);
                    sb.Append(f, i, j - i); i = j;
                }
                else if (char.IsLetter(ch) || ch == '$')
                {
                    int j = i;
                    while (j < n && IsIdent(f[j])) j++;
                    string tok = f.Substring(i, j - i);
                    int k = j;
                    while (k < n && f[k] == ' ') k++;
                    int r, c; bool ar, ac;
                    if (!(k < n && f[k] == '(') && TryParse(tok, out r, out c, out ar, out ac))
                    {
                        int role = (j < n && f[j] == ':') ? 1 : (i > 0 && f[i - 1] == ':') ? 2 : 0;
                        if (fn(ref r, ref c, ar, ac, role)) sb.Append(ac ? "$" : "").Append(Sheet.ColName(c)).Append(ar ? "$" : "").Append(r + 1);
                        else sb.Append("#REF!");
                    }
                    else sb.Append(tok);
                    i = j;
                }
                else if (char.IsDigit(ch))
                {
                    int j = i;
                    while (j < n && (char.IsDigit(f[j]) || f[j] == '.')) j++;
                    if (j < n && (f[j] == 'e' || f[j] == 'E'))
                    {
                        int k = j + 1;
                        if (k < n && (f[k] == '+' || f[k] == '-')) k++;
                        if (k < n && char.IsDigit(f[k])) { while (k < n && char.IsDigit(f[k])) k++; j = k; }
                    }
                    sb.Append(f, i, j - i); i = j;
                }
                else { sb.Append(ch); i++; }
            }
            return sb.ToString();
        }
        public static string Shift(string f, int dr, int dc)
        {
            if (dr == 0 && dc == 0) return f;
            return Transform(f, delegate(ref int r, ref int c, bool ar, bool ac, int role)
            {
                if (!ar) r += dr;
                if (!ac) c += dc;
                return r >= 0 && c >= 0;
            });
        }
        // n>0: at に n 行(列)挿入 / n<0: at から -n 行(列)削除
        public static string Restructure(string f, bool isRow, int at, int n)
        {
            return Transform(f, delegate(ref int r, ref int c, bool ar, bool ac, int role)
            {
                int x = isRow ? r : c;
                if (n > 0) { if (x >= at) x += n; }
                else
                {
                    int cnt = -n;
                    if (x >= at + cnt) x -= cnt;
                    else if (x >= at)
                    {
                        if (role == 1) x = at; else if (role == 2) x = at - 1; else return false;
                        if (x < 0) return false;
                    }
                }
                if (isRow) r = x; else c = x;
                return true;
            });
        }
    }

    // ---------------------------------------------------------------- 数式
    class Parser
    {
        Sheet sh; string s; int p;
        static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        public Parser(Sheet sheet, string f) { sh = sheet; s = f; p = 1; }

        public object Run()
        {
            object v = Sc(Expr());
            Ws();
            if (p < s.Length) throw new FormulaException(Err.Syntax);
            return v == null ? (object)0.0 : v;
        }
        void Ws() { while (p < s.Length && char.IsWhiteSpace(s[p])) p++; }
        bool Eat(string t)
        {
            Ws();
            if (p + t.Length <= s.Length && string.CompareOrdinal(s, p, t, 0, t.Length) == 0) { p += t.Length; return true; }
            return false;
        }
        object Sc(object v)
        {
            RangeVal rv = v as RangeVal;
            if (rv == null) return v;
            if (rv.R1 == rv.R2 && rv.C1 == rv.C2) return sh.Eval(rv.R1, rv.C1);
            return Err.Value;
        }
        object Expr()
        {
            object a = Concat();
            while (true)
            {
                string op;
                if (Eat("<=")) op = "<="; else if (Eat(">=")) op = ">="; else if (Eat("<>")) op = "<>";
                else if (Eat("<")) op = "<"; else if (Eat(">")) op = ">"; else if (Eat("=")) op = "="; else break;
                object b = Concat();
                a = Sc(a); b = Sc(b);
                if (a is Err) continue;
                if (b is Err) { a = b; continue; }
                int c = Compare(a, b);
                a = op == "=" ? c == 0 : op == "<>" ? c != 0 : op == "<" ? c < 0 : op == ">" ? c > 0 : op == "<=" ? c <= 0 : c >= 0;
            }
            return a;
        }
        public static int Compare(object a, object b)
        {
            bool an = a == null || a is double || a is bool, bn = b == null || b is double || b is bool;
            if (a == null && b is string) return string.Compare("", (string)b, StringComparison.OrdinalIgnoreCase);
            if (b == null && a is string) return string.Compare((string)a, "", StringComparison.OrdinalIgnoreCase);
            if (an && bn) { double x, y; Sheet.Num(a, out x); Sheet.Num(b, out y); return x.CompareTo(y); }
            if (an) return -1;
            if (bn) return 1;
            return string.Compare(Sheet.Fmt(a), Sheet.Fmt(b), StringComparison.OrdinalIgnoreCase);
        }
        object Concat()
        {
            object a = Add();
            while (Eat("&"))
            {
                object b = Sc(Add()); a = Sc(a);
                if (a is Err) continue;
                if (b is Err) { a = b; continue; }
                a = Sheet.Fmt(a) + Sheet.Fmt(b);
            }
            return a;
        }
        object Arith(object a, object b, char op)
        {
            a = Sc(a); b = Sc(b);
            if (a is Err) return a;
            if (b is Err) return b;
            double x, y;
            if (!Sheet.Num(a, out x) || !Sheet.Num(b, out y)) return Err.Value;
            double r;
            switch (op)
            {
                case '+': r = x + y; break;
                case '-': r = x - y; break;
                case '*': r = x * y; break;
                case '/': if (y == 0) return Err.Div0; r = x / y; break;
                default: r = Math.Pow(x, y); break;
            }
            if (double.IsNaN(r) || double.IsInfinity(r)) return Err.Num;
            return r;
        }
        object Add()
        {
            object a = Mul();
            while (true)
            {
                if (Eat("+")) a = Arith(a, Mul(), '+');
                else if (Eat("-")) a = Arith(a, Mul(), '-');
                else return a;
            }
        }
        object Mul()
        {
            object a = Pow();
            while (true)
            {
                if (Eat("*")) a = Arith(a, Pow(), '*');
                else if (Eat("/")) a = Arith(a, Pow(), '/');
                else return a;
            }
        }
        object Pow()
        {
            object a = Unary();
            while (Eat("^")) a = Arith(a, Unary(), '^');
            return a;
        }
        object Unary()
        {
            if (Eat("-")) return Arith(0.0, Unary(), '-');
            if (Eat("+")) return Unary();
            object v = Primary();
            while (Eat("%")) v = Arith(v, 100.0, '/');
            return v;
        }
        object Primary()
        {
            Ws();
            if (p >= s.Length) throw new FormulaException(Err.Syntax);
            char ch = s[p];
            if (ch == '(')
            {
                p++;
                object v = Expr();
                if (!Eat(")")) throw new FormulaException(Err.Syntax);
                return v;
            }
            if (ch == '"')
            {
                StringBuilder sb = new StringBuilder();
                p++;
                while (true)
                {
                    if (p >= s.Length) throw new FormulaException(Err.Syntax);
                    if (s[p] == '"') { if (p + 1 < s.Length && s[p + 1] == '"') { sb.Append('"'); p += 2; continue; } p++; break; }
                    sb.Append(s[p++]);
                }
                return sb.ToString();
            }
            if (char.IsDigit(ch) || ch == '.')
            {
                int st = p;
                while (p < s.Length && (char.IsDigit(s[p]) || s[p] == '.')) p++;
                if (p < s.Length && (s[p] == 'e' || s[p] == 'E'))
                {
                    int k = p + 1;
                    if (k < s.Length && (s[k] == '+' || s[k] == '-')) k++;
                    if (k < s.Length && char.IsDigit(s[k])) { while (k < s.Length && char.IsDigit(s[k])) k++; p = k; }
                }
                double d;
                if (!double.TryParse(s.Substring(st, p - st), NumberStyles.Float, Inv, out d)) throw new FormulaException(Err.Syntax);
                return d;
            }
            if (ch == '#')
            {
                if (Eat("#REF!")) return Err.Ref;
                throw new FormulaException(Err.Syntax);
            }
            if (char.IsLetter(ch) || ch == '$')
            {
                string tok = Ident();
                Ws();
                if (p < s.Length && s[p] == '(')
                {
                    p++;
                    List<object> args = new List<object>();
                    if (!Eat(")"))
                    {
                        while (true)
                        {
                            args.Add(Expr());
                            if (Eat(",")) continue;
                            if (Eat(")")) break;
                            throw new FormulaException(Err.Syntax);
                        }
                    }
                    return Call(tok.ToUpperInvariant(), args);
                }
                int r, c; bool ar, ac;
                if (Refs.TryParse(tok, out r, out c, out ar, out ac))
                {
                    RangeVal rv = new RangeVal();
                    rv.R1 = rv.R2 = r; rv.C1 = rv.C2 = c;
                    if (p < s.Length && s[p] == ':')
                    {
                        p++;
                        int r2, c2;
                        if (!Refs.TryParse(Ident(), out r2, out c2, out ar, out ac)) throw new FormulaException(Err.Syntax);
                        rv.R1 = Math.Min(r, r2); rv.R2 = Math.Max(r, r2); rv.C1 = Math.Min(c, c2); rv.C2 = Math.Max(c, c2);
                    }
                    return rv;
                }
                if (tok.Equals("TRUE", StringComparison.OrdinalIgnoreCase)) return true;
                if (tok.Equals("FALSE", StringComparison.OrdinalIgnoreCase)) return false;
                throw new FormulaException(Err.Name);
            }
            throw new FormulaException(Err.Syntax);
        }
        string Ident()
        {
            int st = p;
            while (p < s.Length && (char.IsLetterOrDigit(s[p]) || s[p] == '$' || s[p] == '_' || s[p] == '.')) p++;
            return s.Substring(st, p - st);
        }

        // ---- 関数
        IEnumerable<object> CellsOf(RangeVal rv)
        {
            int ur, uc; sh.Used(out ur, out uc);
            int r2 = Math.Min(rv.R2, ur), c2 = Math.Min(rv.C2, uc);
            for (int r = rv.R1; r <= r2; r++) for (int c = rv.C1; c <= c2; c++) yield return sh.Eval(r, c);
        }
        List<double> Nums(List<object> a)
        {
            List<double> l = new List<double>();
            foreach (object o in a)
            {
                RangeVal rv = o as RangeVal;
                if (rv != null)
                {
                    foreach (object v in CellsOf(rv))
                    {
                        if (v is double) l.Add((double)v);
                        else if (v is Err) throw new ArgException((Err)v);
                    }
                }
                else
                {
                    if (o is Err) throw new ArgException((Err)o);
                    double d;
                    if (!Sheet.Num(o, out d)) throw new ArgException(Err.Value);
                    l.Add(d);
                }
            }
            return l;
        }
        List<object> Flat(List<object> a)
        {
            List<object> l = new List<object>();
            foreach (object o in a)
            {
                RangeVal rv = o as RangeVal;
                if (rv != null) l.AddRange(CellsOf(rv)); else l.Add(o);
            }
            return l;
        }
        object V(List<object> a, int i)
        {
            if (i >= a.Count) throw new ArgException(Err.Value);
            object v = Sc(a[i]);
            if (v is Err) throw new ArgException((Err)v);
            return v;
        }
        double N(List<object> a, int i)
        {
            double d;
            if (!Sheet.Num(V(a, i), out d)) throw new ArgException(Err.Value);
            return d;
        }
        double N(List<object> a, int i, double def) { return i < a.Count ? N(a, i) : def; }
        string T(List<object> a, int i) { return Sheet.Fmt(V(a, i)); }
        bool B(List<object> a, int i)
        {
            object v = V(a, i);
            if (v is bool) return (bool)v;
            if (v == null) return false;
            if (v is double) return (double)v != 0;
            string t = (string)v;
            if (t.Equals("TRUE", StringComparison.OrdinalIgnoreCase)) return true;
            if (t.Equals("FALSE", StringComparison.OrdinalIgnoreCase)) return false;
            throw new ArgException(Err.Value);
        }
        RangeVal Rng(List<object> a, int i)
        {
            RangeVal rv = i < a.Count ? a[i] as RangeVal : null;
            if (rv == null) throw new ArgException(Err.Value);
            return rv;
        }
        static double RoundTo(double x, double digits, int mode)
        {
            try
            {
                decimal f = (decimal)Math.Pow(10, Math.Abs(digits));
                decimal v = digits >= 0 ? (decimal)x * f : (decimal)x / f, q;
                if (mode == 0) q = Math.Round(v, MidpointRounding.AwayFromZero);
                else if (mode > 0) q = v >= 0 ? Math.Ceiling(v) : Math.Floor(v);
                else q = Math.Truncate(v);
                return (double)(digits >= 0 ? q / f : q * f);
            }
            catch (OverflowException) { return x; }
        }
        Predicate<object> Crit(object crit)
        {
            string op = "="; object target = crit;
            string cs = crit as string;
            if (cs != null)
            {
                foreach (string o in new string[] { "<=", ">=", "<>", "<", ">", "=" })
                    if (cs.StartsWith(o, StringComparison.Ordinal)) { op = o; cs = cs.Substring(o.Length); break; }
                double d;
                if (Sheet.TryNum(cs, out d)) target = d; else target = cs;
            }
            bool isNum = target is double;
            double tn = isNum ? (double)target : 0;
            string ts = isNum ? null : Sheet.Fmt(target);
            return delegate(object v)
            {
                int cmp;
                if (isNum) { if (!(v is double)) return op == "<>"; cmp = ((double)v).CompareTo(tn); }
                else { if (v is double || v is Err) return op == "<>"; cmp = string.Compare(Sheet.Fmt(v), ts, StringComparison.OrdinalIgnoreCase); }
                return op == "=" ? cmp == 0 : op == "<>" ? cmp != 0 : op == "<" ? cmp < 0 : op == ">" ? cmp > 0 : op == "<=" ? cmp <= 0 : cmp >= 0;
            };
        }
        object Call(string name, List<object> a)
        {
            if (name == "IFERROR")
            {
                if (a.Count != 2) return Err.Value;
                object v = Sc(a[0]);
                return v is Err ? Sc(a[1]) : v;
            }
            try { return Call2(name, a); }
            catch (ArgException ex) { return ex.E; }
        }
        object Call2(string name, List<object> a)
        {
            List<double> l; double x, y; string t; int i, n;
            switch (name)
            {
                case "SUM": x = 0; foreach (double d in Nums(a)) x += d; return x;
                case "PRODUCT": x = 1; foreach (double d in Nums(a)) x *= d; return x;
                case "AVERAGE": l = Nums(a); if (l.Count == 0) return Err.Div0; x = 0; foreach (double d in l) x += d; return x / l.Count;
                case "MIN": l = Nums(a); if (l.Count == 0) return 0.0; x = l[0]; foreach (double d in l) if (d < x) x = d; return x;
                case "MAX": l = Nums(a); if (l.Count == 0) return 0.0; x = l[0]; foreach (double d in l) if (d > x) x = d; return x;
                case "MEDIAN":
                    l = Nums(a); if (l.Count == 0) return Err.Num; l.Sort();
                    return l.Count % 2 == 1 ? l[l.Count / 2] : (l[l.Count / 2 - 1] + l[l.Count / 2]) / 2;
                case "COUNT": n = 0; foreach (object o in Flat(a)) if (o is double) n++; return (double)n;
                case "COUNTA": n = 0; foreach (object o in Flat(a)) if (o != null && !(o is string && (string)o == "")) n++; return (double)n;
                case "IF": return B(a, 0) ? Sc(a.Count > 1 ? a[1] : true) : (a.Count > 2 ? Sc(a[2]) : false);
                case "AND": for (i = 0; i < a.Count; i++) if (!B(a, i)) return false; return true;
                case "OR": for (i = 0; i < a.Count; i++) if (B(a, i)) return true; return false;
                case "NOT": return !B(a, 0);
                case "ROUND": return RoundTo(N(a, 0), Math.Truncate(N(a, 1, 0)), 0);
                case "ROUNDUP": return RoundTo(N(a, 0), Math.Truncate(N(a, 1, 0)), 1);
                case "ROUNDDOWN": return RoundTo(N(a, 0), Math.Truncate(N(a, 1, 0)), -1);
                case "INT": return Math.Floor(N(a, 0));
                case "ABS": return Math.Abs(N(a, 0));
                case "SQRT": x = N(a, 0); if (x < 0) return Err.Num; return Math.Sqrt(x);
                case "POWER": return Arith(N(a, 0), N(a, 1), '^');
                case "MOD": x = N(a, 0); y = N(a, 1); if (y == 0) return Err.Div0; return x - y * Math.Floor(x / y);
                case "PI": return Math.PI;
                case "LEN": return (double)T(a, 0).Length;
                case "LEFT": t = T(a, 0); n = (int)N(a, 1, 1); if (n < 0) return Err.Value; return t.Substring(0, Math.Min(n, t.Length));
                case "RIGHT": t = T(a, 0); n = (int)N(a, 1, 1); if (n < 0) return Err.Value; n = Math.Min(n, t.Length); return t.Substring(t.Length - n);
                case "MID":
                    t = T(a, 0); i = (int)N(a, 1); n = (int)N(a, 2);
                    if (i < 1 || n < 0) return Err.Value;
                    if (i > t.Length) return "";
                    return t.Substring(i - 1, Math.Min(n, t.Length - i + 1));
                case "UPPER": return T(a, 0).ToUpperInvariant();
                case "LOWER": return T(a, 0).ToLowerInvariant();
                case "TRIM": return Regex.Replace(T(a, 0).Trim(), " {2,}", " ");
                case "CONCAT":
                case "CONCATENATE":
                    {
                        StringBuilder sb = new StringBuilder();
                        foreach (object o in Flat(a)) { if (o is Err) return o; sb.Append(Sheet.Fmt(o)); }
                        return sb.ToString();
                    }
                case "VALUE": if (!Sheet.TryNum(T(a, 0), out x)) return Err.Value; return x;
                case "SUBSTITUTE": t = T(a, 1); return t.Length == 0 ? T(a, 0) : T(a, 0).Replace(t, T(a, 2));
                case "FIND":
                    t = T(a, 1); n = (int)N(a, 2, 1);
                    if (n < 1 || n > t.Length + 1) return Err.Value;
                    i = t.IndexOf(T(a, 0), n - 1, StringComparison.Ordinal);
                    if (i < 0) return Err.Value;
                    return (double)(i + 1);
                case "TODAY": return DateTime.Now.ToString("yyyy/MM/dd");
                case "NOW": return DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss");
                case "COUNTIF":
                    {
                        Predicate<object> pr = Crit(V(a, 1)); n = 0;
                        foreach (object o in CellsOf(Rng(a, 0))) if (pr(o)) n++;
                        return (double)n;
                    }
                case "SUMIF":
                    {
                        RangeVal rv = Rng(a, 0), sv = a.Count > 2 ? Rng(a, 2) : rv;
                        Predicate<object> pr = Crit(V(a, 1));
                        int ur, uc; sh.Used(out ur, out uc); x = 0;
                        for (int r = rv.R1; r <= Math.Min(rv.R2, ur); r++)
                            for (int c = rv.C1; c <= Math.Min(rv.C2, uc); c++)
                                if (pr(sh.Eval(r, c)))
                                {
                                    object o = sh.Eval(sv.R1 + r - rv.R1, sv.C1 + c - rv.C1);
                                    if (o is double) x += (double)o;
                                }
                        return x;
                    }
                case "VLOOKUP":
                    {
                        object key = V(a, 0); RangeVal rv = Rng(a, 1); n = (int)N(a, 2);
                        if (n < 1 || n > rv.C2 - rv.C1 + 1) return Err.Ref;
                        bool approx = a.Count > 3 ? B(a, 3) : true;
                        int ur, uc; sh.Used(out ur, out uc);
                        int best = -1;
                        for (int r = rv.R1; r <= Math.Min(rv.R2, ur); r++)
                        {
                            object v = sh.Eval(r, rv.C1);
                            if (v == null || v is Err) continue;
                            int cmp = Compare(v, key);
                            if (approx) { if (cmp <= 0) best = r; else break; }
                            else if (cmp == 0) { best = r; break; }
                        }
                        if (best < 0) return Err.NA;
                        object res = sh.Eval(best, rv.C1 + n - 1);
                        return res == null ? (object)0.0 : res;
                    }
            }
            throw new FormulaException(Err.Name);
        }
    }

    // ---------------------------------------------------------------- CSV
    static class Csv
    {
        public static List<string[]> Parse(string text, char delim)
        {
            List<string[]> rows = new List<string[]>();
            List<string> row = new List<string>();
            StringBuilder sb = new StringBuilder();
            bool q = false, any = false;
            int n = text.Length;
            for (int i = 0; i < n; i++)
            {
                char ch = text[i];
                if (q)
                {
                    if (ch == '"') { if (i + 1 < n && text[i + 1] == '"') { sb.Append('"'); i++; } else q = false; }
                    else sb.Append(ch);
                }
                else if (ch == '"' && sb.Length == 0) { q = true; any = true; }
                else if (ch == delim) { row.Add(sb.ToString()); sb.Length = 0; any = true; }
                else if (ch == '\r' || ch == '\n')
                {
                    if (ch == '\r' && i + 1 < n && text[i + 1] == '\n') i++;
                    row.Add(sb.ToString()); sb.Length = 0;
                    rows.Add(row.ToArray()); row.Clear(); any = false;
                }
                else { sb.Append(ch); any = true; }
            }
            if (any || sb.Length > 0 || row.Count > 0) { row.Add(sb.ToString()); rows.Add(row.ToArray()); }
            return rows;
        }
        public static string Quote(string s, char delim)
        {
            if (s.IndexOf(delim) >= 0 || s.IndexOf('"') >= 0 || s.IndexOf('\n') >= 0 || s.IndexOf('\r') >= 0)
                return "\"" + s.Replace("\"", "\"\"") + "\"";
            return s;
        }
        public static Encoding Detect(byte[] b, out int skip)
        {
            skip = 0;
            if (b.Length >= 3 && b[0] == 0xEF && b[1] == 0xBB && b[2] == 0xBF) { skip = 3; return new UTF8Encoding(true); }
            if (b.Length >= 2 && b[0] == 0xFF && b[1] == 0xFE) { skip = 2; return Encoding.Unicode; }
            if (b.Length >= 2 && b[0] == 0xFE && b[1] == 0xFF) { skip = 2; return Encoding.BigEndianUnicode; }
            try { new UTF8Encoding(false, true).GetString(b); return new UTF8Encoding(false); }
            catch (ArgumentException) { return Encoding.GetEncoding(932); }
        }
    }

    delegate bool KeyFn(Keys k);
    delegate bool MouseFn(MouseEventArgs e);
    class Grid : DataGridView
    {
        public KeyFn CmdKey;
        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (CmdKey != null && CmdKey(keyData)) return true;
            return base.ProcessCmdKey(ref msg, keyData);
        }
        // アンカー(選択の起点)を動かさずにアクティブセルだけ移動する
        public IntFn ZoomWheel;
        protected override void OnMouseWheel(MouseEventArgs e)
        {
            if ((ModifierKeys & Keys.Control) != 0 && ZoomWheel != null) { ZoomWheel(e.Delta > 0 ? 1 : -1); return; }
            base.OnMouseWheel(e);
        }
        public MouseFn PreMouseDown, PreMouseMove, PreMouseUp, PreDoubleClick;
        protected override void OnMouseDown(MouseEventArgs e) { if (PreMouseDown != null && PreMouseDown(e)) return; base.OnMouseDown(e); }
        protected override void OnMouseMove(MouseEventArgs e) { if (PreMouseMove != null && PreMouseMove(e)) return; base.OnMouseMove(e); }
        protected override void OnMouseUp(MouseEventArgs e) { if (PreMouseUp != null && PreMouseUp(e)) return; base.OnMouseUp(e); }
        protected override void OnMouseDoubleClick(MouseEventArgs e) { if (PreDoubleClick != null && PreDoubleClick(e)) return; base.OnMouseDoubleClick(e); }
        public void MoveKeepAnchor(int c, int r) { SetCurrentCellAddressCore(c, r, false, true, false); }
        static readonly FieldInfo AnchorField = typeof(DataGridView).GetField("ptAnchorCell", BindingFlags.Instance | BindingFlags.NonPublic);
        public bool GetAnchor(out int r, out int c)
        {
            r = c = -1;
            if (AnchorField == null) return false;
            Point p = (Point)AnchorField.GetValue(this);
            r = p.Y; c = p.X;
            return r >= 0 && c >= 0 && r < RowCount && c < ColumnCount;
        }
    }

    delegate void IntFn(int d);
    // セルの書式 (保存済みのインスタンスは書き換えず、必ず Clone して使う)
    class CellFmt
    {
        public bool B, I, U; public int Fg, Bg;   // Fg/Bg: ARGB、0 = 指定なし
        // 罫線: 1=上 2=下 4=左 8=右、太線は 16=上 32=下 64=左 128=右。
        // 線が二重にならないよう、上と左は「上のセルの下」「左のセルの右」として持ち、1 行目・A 列だけが上・左を自分で持つ
        public int Bd;
        public const int T = 1, Bo = 2, L = 4, R = 8;
        public string Fn;   // フォント名。null = 既定 (Meiryo UI)
        public float Sz;    // 文字サイズ (ポイント、100% 表示時)。0 = 既定 (10)
        public bool IsEmpty { get { return !B && !I && !U && Fg == 0 && Bg == 0 && Bd == 0 && Fn == null && Sz == 0; } }
        public CellFmt Clone() { return (CellFmt)MemberwiseClone(); }
        public static bool Same(CellFmt a, CellFmt b)
        {
            bool ae = a == null || a.IsEmpty, be = b == null || b.IsEmpty;
            if (ae || be) return ae && be;
            return a.B == b.B && a.I == b.I && a.U == b.U && a.Fg == b.Fg && a.Bg == b.Bg && a.Bd == b.Bd && a.Fn == b.Fn && a.Sz == b.Sz;
        }
    }
    class Change { public int R, C; public string Old, New; }
    class FChange { public int R, C; public CellFmt Old, New; }
    class UndoItem
    {
        public List<Change> Changes; public Dictionary<long, string> Before, After;
        public List<FChange> FChanges; public Dictionary<long, CellFmt> FBefore, FAfter;
    }

    // ---------------------------------------------------------------- メイン画面
    class MainForm : Form
    {
        static string App { get { return L.T("ゆうりちゃんエディタ"); } }
        internal Sheet sheet = new Sheet();
        internal Grid grid; TextBox nameBox, fxBox;
        int anchorR, anchorC; bool selecting, showFormulas;
        ToolStripStatusLabel stMsg, stSum, stChars;
        ToolStripMenuItem miHeader, miFreeze;
        internal int rows = 65536, cols = 256; int editR = -1, editC = -1;
        internal const int MaxCols = 1000, MaxRows = 1048576;
        int defRows = 65536, defCols = 256;   // 行数の上限 (= シートの行数) と列数。設定で変更可
        string langSetting;   // null = Windows の表示言語に合わせる / "ja" / "en"
        int rowH; long heightCalls;
        int builtRows = -1, builtCols = -1;   // 直近に表を組み立てたときの行数の上限と列数
        bool bigSel; int bR1, bC1, bR2, bC2;   // 大きな範囲の選択は、セルを 1 つずつ選択状態にせず範囲だけ覚えて描く
        internal bool macroRunning; bool recording, codeColor = true;
        List<string> recLines = new List<string>();
        Dictionary<int, int> langCache = new Dictionary<int, int>();
        ToolStripMenuItem miRec, miCode; MacroForm macroForm; string macroText; Font monoFont;
        bool plain, plainEndNl = true; string plainEol = "\r\n";   // plain: コード/テキストとして 1 行 = A 列 1 セルで扱う
        float scale = 1f, fontSize = 10f;
        string path; Encoding enc = new UTF8Encoding(true); char delim = ','; bool modified;
        Stack<UndoItem> undo = new Stack<UndoItem>(), redo = new Stack<UndoItem>();
        string[,] clipRaw; int clipR, clipC; string clipText; bool clipCut;
        FindForm findForm;
        Dictionary<long, CellFmt> fmts = new Dictionary<long, CellFmt>();
        Dictionary<int, Font> fontCache = new Dictionary<int, Font>();
        CellFmt[,] clipFmt;
        int zoom = 100, lastFg = unchecked((int)0xFFE53935), lastBg = unchecked((int)0xFFFFF59D);
        ToolStripDropDownButton zoomLabel; ToolStripSplitButton fgBtn, bgBtn;
        const string DefFont = "Meiryo UI"; const float DefSize = 10f;
        ToolStripComboBox fontBox, sizeBox; bool syncingFont, fontsLoaded;
        Dictionary<string, Font> cellFonts = new Dictionary<string, Font>();
        Dictionary<int, int> rowTall = new Dictionary<int, int>();   // 大きな文字のある行 → 必要な高さ
        ToolStripButton undoBtn, redoBtn; Form helpForm;
        internal bool dark; Color cFore = Color.Black; Panel barPanel; Label fxLabel;
        ToolStripMenuItem miDark; ToolStripButton darkBtn; ToolStripDropDownButton borderBtn;
        bool showGrid = true; ToolStripMenuItem miGrid; ToolStripButton gridBtn;   // 枠線 (セルの区切りの薄い線) の表示
        List<ToolStripItem> themedIcons = new List<ToolStripItem>();
        Color InkColor { get { return dark ? Color.FromArgb(215, 215, 215) : Color.FromArgb(70, 70, 70); } }
        string BaseFont { get { return dark ? "MS Gothic" : DefFont; } }   // ダークモードはコマンド プロンプト風に等幅で表示する
        [DllImport("dwmapi.dll")] static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int value, int size);
        ToolStripButton freezeBtn; string lastFind; bool lastFindCs;
        // データベース (.db) を開いているときの状態
        internal string dbPath, dbTable; string dbRowid = "_rowid_"; bool dbHasRowid, dbReadOnly, dbBackedUp, dbSyncing;
        List<string> dbCols = new List<string>(), dbTypes = new List<string>();
        Dictionary<long, string[]> dbOrig = new Dictionary<long, string[]>();
        ToolStripItem[] dbItems; ToolStripComboBox dbCombo;

        public MainForm(string file)
        {
            using (Graphics g = CreateGraphics()) scale = g.DpiX / 96f;
            L.En = !string.Equals(CultureInfo.CurrentUICulture.TwoLetterISOLanguageName, "ja", StringComparison.OrdinalIgnoreCase);
            LoadSettings();
            if (langSetting != null) L.En = langSetting == "en";
            string envLang = Environment.GetEnvironmentVariable("YUURI_LANG");   // 動作確認用
            if (envLang == "en") L.En = true; else if (envLang == "ja") L.En = false;
            rows = defRows; cols = defCols;
            Font = new Font("Meiryo UI", 9f);
            ClientSize = new Size((int)(1100 * scale), (int)(680 * scale));
            StartPosition = FormStartPosition.CenterScreen;
            Icon = AppIcon();

            grid = new Grid();
            grid.CmdKey = OnCmdKey;
            grid.ZoomWheel = delegate(int d) { Zoom(d); };
            grid.PreMouseDown = delegate(MouseEventArgs e) { return Fill_MouseDown(e) || ColHead_MouseDown(e); };
            grid.PreMouseMove = delegate(MouseEventArgs e) { return ColHead_MouseMove(e) || Fill_MouseMove(e); };
            grid.PreMouseUp = delegate(MouseEventArgs e) { return ColHead_MouseUp(e) || Fill_MouseUp(e); };
            grid.PreDoubleClick = Fill_DoubleClick;
            grid.Paint += Fill_Paint;
            grid.Dock = DockStyle.Fill;
            grid.VirtualMode = true;
            grid.AllowUserToAddRows = false; grid.AllowUserToDeleteRows = false; grid.AllowUserToOrderColumns = false;
            grid.AllowUserToResizeRows = false;
            grid.SelectionMode = DataGridViewSelectionMode.RowHeaderSelect;
            grid.EditMode = DataGridViewEditMode.EditOnKeystrokeOrF2;
            grid.ClipboardCopyMode = DataGridViewClipboardCopyMode.Disable;
            grid.BorderStyle = BorderStyle.None;
            grid.BackgroundColor = Color.FromArgb(236, 236, 236);
            grid.GridColor = Color.FromArgb(214, 214, 214);
            grid.EnableHeadersVisualStyles = false;
            grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(242, 242, 242);
            grid.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            grid.RowHeadersDefaultCellStyle.BackColor = Color.FromArgb(242, 242, 242);
            grid.RowHeadersWidthSizeMode = DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            grid.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            grid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(204, 226, 250);
            grid.DefaultCellStyle.SelectionForeColor = Color.Black;
            PropertyInfo pi = typeof(DataGridView).GetProperty("DoubleBuffered", BindingFlags.Instance | BindingFlags.NonPublic);
            if (pi != null) pi.SetValue(grid, true, null);
            grid.CellValueNeeded += delegate(object s, DataGridViewCellValueEventArgs e) { e.Value = sheet.Raw(e.RowIndex, e.ColumnIndex) ?? ""; };
            grid.CellValuePushed += delegate(object s, DataGridViewCellValueEventArgs e) { SetCell(e.RowIndex, e.ColumnIndex, e.Value == null ? null : e.Value.ToString()); };
            grid.CellFormatting += Grid_CellFormatting;
            grid.CellPainting += Grid_CellPainting;
            grid.RowHeightInfoNeeded += delegate(object o, DataGridViewRowHeightInfoNeededEventArgs e) { heightCalls++; if (rowH > 0) { int th; e.Height = rowTall.Count > 0 && rowTall.TryGetValue(e.RowIndex, out th) && th > rowH ? th : rowH; e.MinimumHeight = 3; } };
            grid.CellMouseDown += delegate(object s, DataGridViewCellMouseEventArgs e)
            {
                if (bigSel && e.Button == MouseButtons.Left) { bigSel = false; grid.Invalidate(); UpdateStatus(); }
            };
            grid.CellBeginEdit += delegate(object s, DataGridViewCellCancelEventArgs e)
            {
                if (dbPath != null && (e.RowIndex == 0 || (dbHasRowid && e.ColumnIndex == 0)))
                {
                    e.Cancel = true;
                    Msg(dbHasRowid ? L.T("1 行目の列名と A 列の rowid は編集できません") : L.T("1 行目の列名は編集できません"));
                    return;
                }
                editR = e.RowIndex; editC = e.ColumnIndex; grid.Invalidate();
            };
            grid.CellEndEdit += delegate(object s, DataGridViewCellEventArgs e) { editR = editC = -1; SyncBar(); grid.Invalidate(); };
            grid.EditingControlShowing += delegate(object s, DataGridViewEditingControlShowingEventArgs e) { e.Control.TextChanged -= EditText_Changed; e.Control.TextChanged += EditText_Changed; };
            grid.DataError += delegate(object s, DataGridViewDataErrorEventArgs e) { e.ThrowException = false; };
            grid.RowPostPaint += Grid_RowPostPaint;
            grid.CurrentCellChanged += delegate { SyncBar(); GrowSoon(); grid.Invalidate(); };
            grid.Scroll += delegate(object s, ScrollEventArgs e) { if (e.ScrollOrientation == ScrollOrientation.VerticalScroll) GrowSoon(); };
            grid.SelectionChanged += delegate
            {
                if (selecting) return;
                if (bigSel) bigSel = false;
                grid.Invalidate();   // 右下の ■ (フィルハンドル) を描き直す
                if (grid.CurrentCell != null && grid.GetCellCount(DataGridViewElementStates.Selected) <= 1)
                { anchorR = grid.CurrentCell.RowIndex; anchorC = grid.CurrentCell.ColumnIndex; }
                UpdateStatus();
            };
            grid.KeyDown += Grid_KeyDown;

            Panel bar = new Panel();
            bar.Dock = DockStyle.Top; bar.Padding = new Padding(4, 3, 4, 3);
            fxBox = new TextBox(); fxBox.Dock = DockStyle.Fill; fxBox.Font = new Font("Meiryo UI", 10f);
            Label fx = new Label(); fx.Text = "fx"; fx.Dock = DockStyle.Left; fx.Width = (int)(34 * scale);
            fx.TextAlign = ContentAlignment.MiddleCenter; fx.ForeColor = Color.Gray; fx.Font = new Font("Times New Roman", 10f, FontStyle.Italic);
            nameBox = new TextBox(); nameBox.Dock = DockStyle.Left; nameBox.Width = (int)(90 * scale);
            nameBox.Font = fxBox.Font; nameBox.TextAlign = HorizontalAlignment.Center;
            bar.Controls.Add(fxBox); bar.Controls.Add(fx); bar.Controls.Add(nameBox);
            barPanel = bar; fxLabel = fx;
            bar.Height = fxBox.PreferredHeight + 6;
            fxBox.KeyDown += Fx_KeyDown;
            nameBox.KeyDown += Name_KeyDown;

            StatusStrip st = new StatusStrip();
            st.RenderMode = ToolStripRenderMode.ManagerRenderMode;
            stMsg = new ToolStripStatusLabel(""); stMsg.Spring = true; stMsg.TextAlign = ContentAlignment.MiddleLeft;
            stSum = new ToolStripStatusLabel("");
            stChars = new ToolStripStatusLabel("");
            st.Items.Add(stMsg); st.Items.Add(stChars); st.Items.Add(stSum);

            ToolStrip tool = BuildToolbar();
            ToolStrip icons = BuildIconBar();
            MenuStrip menu = BuildMenu();
            Controls.Add(grid); Controls.Add(bar); Controls.Add(tool); Controls.Add(icons); Controls.Add(menu); Controls.Add(st);
            MainMenuStrip = menu;

            ApplyTheme();
            BuildGrid();
            AllowDrop = true;
            DragEnter += delegate(object s, DragEventArgs e) { if (e.Data.GetDataPresent(DataFormats.FileDrop)) e.Effect = DragDropEffects.Copy; };
            DragDrop += delegate(object s, DragEventArgs e)
            {
                string[] f = e.Data.GetData(DataFormats.FileDrop) as string[];
                if (f != null && f.Length > 0 && ConfirmDiscard()) OpenFile(f[0]);
            };
            FormClosing += delegate(object s, FormClosingEventArgs e) { if (!ConfirmDiscard()) e.Cancel = true; };
            UpdateTitle();
            if (file != null && File.Exists(file)) OpenFile(file);
        }

        // 動作確認用: 画面を操作して PNG に描き出す (--shot out.png file.csv)
        bool testMode;
        internal static bool Automated = false;
        static System.Drawing.Icon appIcon;
        internal static System.Drawing.Icon AppIcon()
        {
            if (appIcon != null) return appIcon;
            try
            {
                using (Stream st = Assembly.GetExecutingAssembly().GetManifestResourceStream("yuuri.ico"))
                    if (st != null) appIcon = new System.Drawing.Icon(st);
            }
            catch (Exception) { }
            if (appIcon == null) appIcon = SystemIcons.Application;
            return appIcon;
        }   // --screenshot などで起動したとき (画面を出して止まらないように)
        protected override bool ShowWithoutActivation { get { return testMode; } }
        // README 用の画像を作る: --screenshot out.png file [選択範囲]  (画面には触らず、ウィンドウの中身だけを PNG にする)
        // 起動してから最初に画面を描き終えるまでの時間とメモリを書き出して終了する
        public void BenchMode(string outFile)
        {
            testMode = true;
            bool done = false;
            Application.Idle += delegate
            {
                if (done || !Visible) return;
                done = true;
                Refresh();
                System.Diagnostics.Process pr = System.Diagnostics.Process.GetCurrentProcess();
                double ms = (DateTime.Now - pr.StartTime).TotalMilliseconds;
                pr.Refresh();
                File.WriteAllText(outFile, "start_ms=" + (int)ms + " working_set_mb=" + (pr.WorkingSet64 / 1048576.0).ToString("0.0") + " private_mb=" + (pr.PrivateMemorySize64 / 1048576.0).ToString("0.0") +
                    " managed_mb=" + (GC.GetTotalMemory(false) / 1048576.0).ToString("0.0") + " grid_rows=" + grid.RowCount + " limit=" + rows + "x" + cols);
                modified = false; Close();
            };
        }
        public void ScreenshotMode(string png, string range)
        {
            testMode = true;
            Shown += delegate
            {
                System.Windows.Forms.Timer tm = new System.Windows.Forms.Timer();
                tm.Interval = 500;
                tm.Tick += delegate
                {
                    tm.Stop();
                    try
                    {
                        bool wantNoGrid = range != null && range.EndsWith("!nogrid", StringComparison.Ordinal);
                        if (wantNoGrid) range = range.Substring(0, range.Length - 7);
                        if (wantNoGrid == showGrid) ToggleGrid(false);
                        if (range != null && range.EndsWith("!dark", StringComparison.Ordinal))
                        {
                            range = range.Substring(0, range.Length - 5);
                            if (!dark) ToggleDark(false);
                        }
                        else if (dark) ToggleDark(false);
                        if (range != null && range.Length > 0)
                        {
                            string[] p = range.Split(':');
                            int r1, c1, r2, c2; bool a, b;
                            if (Refs.TryParse(p[0], out r1, out c1, out a, out b))
                            {
                                r2 = r1; c2 = c1;
                                if (p.Length > 1) Refs.TryParse(p[1], out r2, out c2, out a, out b);
                                grid.ClearSelection(); grid.CurrentCell = Cell(c1, r1); UpdateStatus();
                                if (r2 != r1 || c2 != c1) SelectRect(r1, c1, r2, c2);
                            }
                        }
                        Msg("");
                        Application.DoEvents();
                        using (Bitmap bmp = new Bitmap(Width, Height))
                        {
                            DrawToBitmap(bmp, new Rectangle(0, 0, Width, Height));
                            Point o = PointToScreen(Point.Empty);
                            Rectangle crop = new Rectangle(o.X - Left, o.Y - Top, ClientSize.Width, ClientSize.Height);
                            using (Bitmap cut = bmp.Clone(crop, bmp.PixelFormat)) cut.Save(png);
                        }
                    }
                    catch (Exception ex) { File.WriteAllText(png + ".txt", ex.ToString()); }
                    modified = false; Close();
                };
                tm.Start();
            };
        }
        public void ShotMode(string png)
        {
            testMode = true;
            Shown += delegate
            {
                System.Windows.Forms.Timer tm = new System.Windows.Forms.Timer();
                tm.Interval = 400;
                tm.Tick += delegate
                {
                    tm.Stop();
                    StringBuilder log = new StringBuilder();
                    string savedClip = null;
                    try { savedClip = Clipboard.GetText(); } catch (Exception) { }
                    try
                    {
                        {
                            // 英語表示のとき、メニュー・ボタン・ツールチップに日本語が残っていないか
                            List<string> left = new List<string>();
                            Regex jp = new Regex("[぀-ヿ一-鿿]");
                            Action<ToolStripItemCollection> walk = null;
                            walk = delegate(ToolStripItemCollection items)
                            {
                                foreach (ToolStripItem it in items)
                                {
                                    if (it.Text != "言語 / Language" && it.Text != "日本語" && (jp.IsMatch(it.Text ?? "") || jp.IsMatch(it.ToolTipText ?? ""))) left.Add(it.Text + " / " + it.ToolTipText);
                                    ToolStripDropDownItem dd = it as ToolStripDropDownItem;
                                    if (dd != null) walk(dd.DropDownItems);
                                }
                            };
                            foreach (Control c in Controls) { ToolStrip t = c as ToolStrip; if (t != null) walk(t.Items); }
                            walk(grid.ContextMenuStrip.Items);
                            log.AppendLine("言語=" + (L.En ? "en" : "ja") + " 日本語が残っている項目=" + left.Count + (left.Count > 0 ? " " + string.Join(" | ", left.ToArray()) : "") + " タイトル=" + Text);
                        }
                        {
                            // 列見出しのドラッグと Shift+クリック
                            Rectangle hb = grid.GetCellDisplayRectangle(1, -1, false), hd = grid.GetCellDisplayRectangle(3, -1, false), hc = grid.GetCellDisplayRectangle(2, -1, false);
                            int hy = hb.Top + hb.Height / 2;
                            bool d1 = ColHead_MouseDown(new MouseEventArgs(MouseButtons.Left, 1, hb.Left + hb.Width / 2, hy, 0));
                            ColHead_MouseMove(new MouseEventArgs(MouseButtons.Left, 0, hc.Left + hc.Width / 2, hy + 40, 0));
                            ColHead_MouseMove(new MouseEventArgs(MouseButtons.Left, 0, hd.Left + hd.Width / 2, hy, 0));
                            ColHead_MouseUp(new MouseEventArgs(MouseButtons.Left, 1, hd.Left + hd.Width / 2, hy, 0));
                            int w1, w2, w3, w4; SelBounds(out w1, out w2, out w3, out w4);
                            log.AppendLine("列見出しドラッグ B→D: 開始=" + d1 + " 選択=" + Sheet.ColName(w2) + (w1 + 1) + ":" + Sheet.ColName(w4) + (w3 + 1) + " (" + stMsg.Text + ") アクティブ=" + nameBox.Text);
                            ColHead_MouseMove(new MouseEventArgs(MouseButtons.None, 0, hb.Left + 5, hy, 0));
                            SelBounds(out w1, out w2, out w3, out w4); log.AppendLine("  離したあとの移動で変わらない: " + Sheet.ColName(w2) + ":" + Sheet.ColName(w4));
                            bool edge = ColHead_MouseDown(new MouseEventArgs(MouseButtons.Left, 1, hb.Right - 1, hy, 0));
                            log.AppendLine("  見出しの境目 (列幅の変更) は通常の処理=" + !edge);
                            OnCmdKey(Keys.Shift | Keys.Right); SelBounds(out w1, out w2, out w3, out w4); log.AppendLine("  Shift+→ で広げる: " + Sheet.ColName(w2) + ":" + Sheet.ColName(w4));
                            grid.ClearSelection(); grid.CurrentCell = Cell(0, 0);
                            ColHead_MouseDown(new MouseEventArgs(MouseButtons.Left, 1, hd.Left + hd.Width / 2, hy, 0)); ColHead_MouseUp(new MouseEventArgs(MouseButtons.Left, 1, hd.Left + hd.Width / 2, hy, 0));
                            SelBounds(out w1, out w2, out w3, out w4); log.AppendLine("  D をクリック: " + Sheet.ColName(w2) + ":" + Sheet.ColName(w4));
                            grid.ClearSelection(); grid.CurrentCell = Cell(0, 0);
                        }
                        grid.CurrentCell = Cell(1, 2); Structure(true, true); log.AppendLine("挿入後 D7=" + sheet.Raw(6, 3) + " → " + sheet.Display(6, 3));
                        DoUndo(); log.AppendLine("元に戻す D6=" + sheet.Raw(5, 3));
                        grid.CurrentCell = Cell(3, 1); Cell(3, 2).Selected = true; Cell(3, 3).Selected = true; Cell(3, 4).Selected = true;
                        Copy(false); grid.ClearSelection(); grid.CurrentCell = Cell(6, 1); Paste();
                        log.AppendLine("貼り付け G2=" + sheet.Raw(1, 6) + " G5=" + sheet.Raw(4, 6));
                        DoUndo();
                        grid.ClearSelection(); grid.CurrentCell = Cell(3, 1);
                        miHeader.Checked = true; SortRows(false);
                        log.AppendLine("降順 A2..A6=" + sheet.Raw(1, 0) + "," + sheet.Raw(2, 0) + "," + sheet.Raw(5, 0) + " msg=" + stMsg.Text);
                        DoUndo();
                        log.AppendLine("検索=" + FindNext("ぶどう", false) + " @" + nameBox.Text);
                        ReplaceAll("みかん", "オレンジ", false); log.AppendLine("置換 A3=" + sheet.Raw(2, 0)); DoUndo();
                        grid.ClearSelection(); grid.CurrentCell = Cell(3, 1); Cell(3, 2).Selected = true; Cell(3, 3).Selected = true; Cell(3, 4).Selected = true;
                        log.AppendLine("status=" + stSum.Text);
                        grid.ClearSelection(); grid.CurrentCell = Cell(1, 1);
                        OnCmdKey(Keys.Control | Keys.Down); log.AppendLine("Ctrl+↓ B2→" + nameBox.Text);
                        OnCmdKey(Keys.Control | Keys.Down); log.AppendLine("Ctrl+↓ →" + nameBox.Text);
                        OnCmdKey(Keys.Control | Keys.Down); log.AppendLine("Ctrl+↓ →" + nameBox.Text);
                        OnCmdKey(Keys.Control | Keys.End); log.AppendLine("Ctrl+End →" + nameBox.Text);
                        grid.CurrentCell = Cell(0, 1);
                        OnCmdKey(Keys.Control | Keys.Shift | Keys.Right); OnCmdKey(Keys.Control | Keys.Shift | Keys.Down);
                        log.AppendLine("Ctrl+Shift+→↓ A2から: 選択=" + grid.GetCellCount(DataGridViewElementStates.Selected) + " アクティブ=" + nameBox.Text + " " + stSum.Text);
                        grid.CurrentCell = Cell(2, 3); OnCmdKey(Keys.Control | Keys.Space);
                        log.AppendLine("Ctrl+Space 選択=" + grid.GetCellCount(DataGridViewElementStates.Selected));
                        OnCmdKey(Keys.Shift | Keys.Space); log.AppendLine("Shift+Space 選択=" + grid.GetCellCount(DataGridViewElementStates.Selected));
                        grid.CurrentCell = Cell(1, 5); AutoSum(); log.AppendLine("AutoSum B6=" + sheet.Raw(5, 1)); DoUndo();
                        grid.CurrentCell = Cell(6, 1); Cell(6, 2).Selected = true; Cell(6, 3).Selected = true; FillSelection("=B2*2");
                        log.AppendLine("Ctrl+Enter G2..G4=" + sheet.Raw(1, 6) + "," + sheet.Raw(2, 6) + "," + sheet.Raw(3, 6)); DoUndo();
                        fxBox.Text = "=B2*C2"; fxBox.SelectionStart = 3; ToggleAbs(fxBox); string a1 = fxBox.Text; ToggleAbs(fxBox); log.AppendLine("F4 " + a1 + " → " + fxBox.Text);
                        grid.CurrentCell = Cell(0, 2); OnCmdKey(Keys.Control | Keys.Subtract); log.AppendLine("Ctrl+- A3=" + sheet.Raw(2, 0)); DoUndo();
                        grid.ClearSelection(); grid.CurrentCell = Cell(3, 1); Cell(3, 2).Selected = true; Cell(3, 3).Selected = true; Cell(3, 4).Selected = true;
                        grid.ClearSelection(); grid.CurrentCell = Cell(0, 0); for (int i = 1; i < 5; i++) Cell(i, 0).Selected = true;
                        Format(0, 0); Format(4, lastBg);
                        grid.ClearSelection(); grid.CurrentCell = Cell(3, 1); Cell(3, 2).Selected = true; Cell(3, 3).Selected = true; Cell(3, 4).Selected = true;
                        Format(3, lastFg); Format(1, 0);
                        grid.ClearSelection(); grid.CurrentCell = Cell(0, 5); OnCmdKey(Keys.Control | Keys.U); Format(3, unchecked((int)0xFF1E63D0));
                        log.AppendLine("書式数=" + fmts.Count + " A1.B=" + GetFmt(0, 0).B + " D3.I=" + GetFmt(2, 3).I + " A6.U=" + GetFmt(5, 0).U);
                        grid.CurrentCell = Cell(0, 2); Structure(true, true); log.AppendLine("行挿入後 D4.I=" + (GetFmt(3, 3) != null) + " D3=" + (GetFmt(2, 3) == null)); DoUndo();
                        log.AppendLine("元に戻す D3.I=" + (GetFmt(2, 3) != null));
                        grid.CurrentCell = Cell(0, 0); Copy(false); grid.CurrentCell = Cell(7, 0); Paste(); log.AppendLine("書式コピー H1.B=" + (GetFmt(0, 7) != null && GetFmt(0, 7).B)); DoUndo();
                        log.AppendLine("貼り付け取消 H1=" + (GetFmt(0, 7) == null));
                        string err;
                        bool okm = RunMacro("Sub T()\n For i = 1 To 3\n  Cells(11 + i, 9).Value = i * 10\n Next\n Range(\"I12:I14\").Font.Bold = True\n Range(\"I15\").Formula = \"=SUM(I12:I14)\"\n Set r = Range(\"I12\")\n r.Interior.Color = RGB(200, 230, 201)\n x = Cells(Rows.Count, 9).End(xlUp).Row\n Range(\"I16\").Value = \"last=\" & x\n For Each c In Range(\"I12:I13\")\n  c.Value = c.Value + 1\n Next\n InsertRows 20, 1\nEnd Sub", "T", out err);
                        log.AppendLine("マクロ=" + okm + " err=" + err + " I12=" + sheet.Raw(11, 8) + " I15=" + sheet.Display(14, 8) + " I16=" + sheet.Raw(15, 8) + " 太字=" + (GetFmt(12, 8) != null && GetFmt(12, 8).B));
                        DoUndo(); log.AppendLine("マクロ取消 I12=" + (sheet.Raw(11, 8) == null)); DoRedo(); log.AppendLine("やり直し I15=" + sheet.Display(14, 8));
                        RunMacro("Sub E()\n Range(\"A1\").Valu = 1\nEnd Sub", "E", out err); log.AppendLine("コンパイルエラー=" + (err ?? "").Trim());
                        RunMacro("Sub E()\n x = 1 / CInt(Range(\"ZZ1\").Value)\nEnd Sub", "E", out err); log.AppendLine("実行時エラー=" + err);
                        ToggleRecord(); SetCell(19, 6, "記録\"テスト"); SetCell(20, 6, "=1+2"); SetCell(21, 6, "42");
                        grid.ClearSelection(); grid.CurrentCell = Cell(6, 19); Format(0, 0); Format(4, lastBg);
                        macroText = ""; recording = false; log.AppendLine("記録=" + string.Join(" | ", recLines.ToArray())); miRec.Checked = false;
                        for (int i = 19; i < 22; i++) SetCell(i, 6, null);
                        string[] codeLines = { "<div class=\"box\">Hello &amp; <b>World</b></div> <!-- HTML -->", "", "#include <stdio.h>", "int main(void) { printf(\"%d\\n\", 42); return 0; } // C", "", "def add(a, b):", "    return a + b  # Python 3" };
                        for (int i = 0; i < codeLines.Length; i++) SetCell(9 + i, 0, codeLines[i]);
                        grid.Columns[0].Width = (int)(430 * scale);
                        log.AppendLine("言語=" + RowLang(9) + "," + RowLang(11) + "," + RowLang(12) + "," + RowLang(14) + "," + RowLang(15) + " 表=" + RowLang(1) + "," + RowLang(5));
                        {
                            string[] cs = { "using System;", "namespace Demo", "public class Item", "List<string> names = new List<string>();", "var total = items.Sum(x => x.Price);",
                                "Console.WriteLine($\"{total}\");", "foreach (var n in names) {", "#include <stdio.h>", "static unsigned int count = 0;", "def f(a, b):", "<div class=\"a\">x</div>", "品名,単価" };
                            List<string> res = new List<string>();
                            foreach (string l in cs) res.Add(Code.Detect(l).ToString());
                            List<Seg> sg = new List<Seg>(); Code.Tokenize("public string Name { get; set; } // 名前", 4, sg);
                            int kws = 0; foreach (Seg g in sg) if (g.Kind == 1) kws++;
                            log.AppendLine("C# 判定=" + string.Join(",", res.ToArray()) + " キーワード数=" + kws + " コメント=" + (sg.Count > 0 && sg[sg.Count - 1].Kind == 3) + " アイコン=" + (Icon != null && Icon != SystemIcons.Application));
                        }
                        {
                            // 色だけ付けた空のセルを含む 2x2 を、データの外側からコピーして貼り付ける
                            int Y = unchecked((int)0xFFFFF59D), G = unchecked((int)0xFFC8E6C9);
                            grid.ClearSelection(); grid.CurrentCell = Cell(10, 11); SelectRect(11, 10, 12, 11);
                            Format(4, Y); Border("all"); Border("thick");
                            grid.ClearSelection(); grid.CurrentCell = Cell(11, 12); Format(4, G); Format(0, 0);
                            SetCell(11, 10, "左上");
                            grid.ClearSelection(); grid.CurrentCell = Cell(10, 11); SelectRect(11, 10, 12, 11);
                            Copy(false);
                            log.AppendLine("コピー範囲=" + clipRaw.GetLength(0) + "x" + clipRaw.GetLength(1) + " (" + stMsg.Text + ")");
                            grid.ClearSelection(); grid.CurrentCell = Cell(14, 15); Paste();
                            CellFmt p1 = GetFmt(15, 14), p2 = GetFmt(15, 15), p3 = GetFmt(16, 14), p4 = GetFmt(16, 15);
                            log.AppendLine("貼り付け先 O16:P17: 値=" + sheet.Raw(15, 14) + " 塗り=" + (p1 != null && p1.Bg == Y) + "," + (p2 != null && p2.Bg == Y) + "," + (p3 != null && p3.Bg == Y) + "," + (p4 != null && p4.Bg == G) + " 太字P17=" + (p4 != null && p4.B));
                            log.AppendLine("貼り付け先の罫線(上下左右+太線): O16=" + EffectiveBorder(15, 14) + " P16=" + EffectiveBorder(15, 15) + " O17=" + EffectiveBorder(16, 14) + " P17=" + EffectiveBorder(16, 15) +
                                "  元: K12=" + EffectiveBorder(11, 10) + " L12=" + EffectiveBorder(11, 11) + " K13=" + EffectiveBorder(12, 10) + " L13=" + EffectiveBorder(12, 11));
                            DoUndo(); log.AppendLine("貼り付け取消: O16 書式なし=" + (GetFmt(15, 14) == null) + " 上隣O15=" + (GetFmt(14, 14) == null) + " 左隣N16=" + (GetFmt(15, 13) == null));
                            grid.ClearSelection(); grid.CurrentCell = Cell(10, 11); SelectRect(11, 10, 12, 11); Copy(true);
                            log.AppendLine("切り取り後の元: K12 値=" + (sheet.Raw(11, 10) == null ? "なし" : "あり") + " 書式=" + (GetFmt(11, 10) == null ? "なし" : "あり") + " 罫線=" + EffectiveBorder(11, 10) + "," + EffectiveBorder(12, 11));
                            grid.ClearSelection(); grid.CurrentCell = Cell(14, 15); Paste();
                            log.AppendLine("切り取り→貼り付け: 値=" + sheet.Raw(15, 14) + " 塗りP17=" + (GetFmt(16, 15) != null && GetFmt(16, 15).Bg == G) + " 罫線O16=" + EffectiveBorder(15, 14));
                            DoUndo(); DoUndo(); DoUndo(); DoUndo(); DoUndo(); DoUndo(); DoUndo(); DoUndo();
                            log.AppendLine("後始末: K12=" + (GetFmt(11, 10) == null) + " 書式数=" + fmts.Count);
                        }
                        {
                            Func<string[], int[], bool, string> ser = delegate(string[] src, int[] ks, bool ctl)
                            {
                                FillSeries f = new FillSeries(src, ctl); List<string> o = new List<string>();
                                foreach (int k in ks) o.Add(f.Value(k, true) ?? "∅");
                                return string.Join(",", o.ToArray());
                            };
                            int[] nx = { 2, 3, 4, 5 }, n1 = { 1, 2, 3 };
                            log.AppendLine("連続: 1,2→" + ser(new[] { "1", "2" }, nx, false) + " | 1→" + ser(new[] { "1" }, n1, false) + " | 1+Ctrl→" + ser(new[] { "1" }, n1, true) +
                                " | 2,4→" + ser(new[] { "2", "4" }, nx, false) + " | 1,2+Ctrl→" + ser(new[] { "1", "2" }, nx, true) + " | 上へ 1,2→" + ser(new[] { "1", "2" }, new[] { -1, -2 }, false) +
                                " | 0.1,0.2→" + ser(new[] { "0.1", "0.2" }, nx, false) + " | 10%,20%→" + ser(new[] { "10%", "20%" }, nx, false));
                            log.AppendLine("連続: 2026/1/30→" + ser(new[] { "2026/1/30" }, n1, false) + " | 2026/01/30→" + ser(new[] { "2026/01/30" }, n1, false) + " | 2026/01/15,2026/02/15→" + ser(new[] { "2026/01/15", "2026/02/15" }, nx, false) +
                                " | 月→" + ser(new[] { "月" }, n1, false) + " | 土→" + ser(new[] { "土" }, n1, false) + " | Mon→" + ser(new[] { "Mon" }, n1, false) + " | 11月→" + ser(new[] { "11月" }, n1, false) +
                                " | Q3→" + ser(new[] { "Q3" }, n1, false));
                            log.AppendLine("連続: item1→" + ser(new[] { "item1" }, n1, false) + " | No.001→" + ser(new[] { "No.001" }, n1, false) + " | 第1回,第3回→" + ser(new[] { "第1回", "第3回" }, nx, false) +
                                " | a1,b1→" + ser(new[] { "a1", "b1" }, nx, false) + " | りんご→" + ser(new[] { "りんご" }, n1, false) + " | 00123→" + ser(new[] { "00123" }, n1, false) +
                                " | =A1*2→" + ser(new[] { "=A1*2" }, n1, false) + " | 1,空→" + ser(new[] { "1", null }, nx, false));
                            // 実際の表で: A40:A41 に 1,2 と色、ドラッグで A42:A46 へ
                            int u00 = undo.Count; log.AppendLine("A40 開始時=" + (sheet.Raw(39, 0) ?? "空"));
                            SetCell(39, 0, "1"); SetCell(40, 0, "2");
                            grid.ClearSelection(); grid.CurrentCell = Cell(0, 39); SelectRect(39, 0, 40, 0); Format(4, unchecked((int)0xFFFFF59D)); Border("all");
                            grid.FirstDisplayedScrollingRowIndex = 36; Application.DoEvents();
                            Rectangle hh = HandleRect();
                            Rectangle tgt = grid.GetCellDisplayRectangle(0, 45, false);
                            bool down = Fill_MouseDown(new MouseEventArgs(MouseButtons.Left, 1, hh.X + 2, hh.Y + 2, 0));
                            Fill_MouseMove(new MouseEventArgs(MouseButtons.Left, 0, tgt.X + 5, tgt.Y + 5, 0));
                            Fill_MouseUp(new MouseEventArgs(MouseButtons.Left, 1, tgt.X + 5, tgt.Y + 5, 0));
                            int sr1, sc1, sr2, sc2; SelBounds(out sr1, out sc1, out sr2, out sc2);
                            log.AppendLine("ドラッグ: ハンドル=" + (!hh.IsEmpty) + " 開始=" + down + " A42..A46=" + sheet.Raw(41, 0) + "," + sheet.Raw(42, 0) + "," + sheet.Raw(43, 0) + "," + sheet.Raw(44, 0) + "," + sheet.Raw(45, 0) + "," + (sheet.Raw(46, 0) ?? "空") +
                                " 色A46=" + (GetFmt(45, 0) != null && GetFmt(45, 0).Bg != 0) + " 罫線A46=" + EffectiveBorder(45, 0) + " 選択=" + Sheet.ColName(sc1) + (sr1 + 1) + ":" + Sheet.ColName(sc2) + (sr2 + 1) + " (" + stMsg.Text + ")");
                            DoUndo(); log.AppendLine("元に戻す: A42=" + (sheet.Raw(41, 0) ?? "空") + " 色=" + (GetFmt(41, 0) == null));
                            // 横方向と、■ のダブルクリック
                            SetCell(39, 2, "月"); AutoFill(39, 2, 39, 2, 39, 5, false);
                            log.AppendLine("横: C40..F40=" + sheet.Raw(39, 2) + "," + sheet.Raw(39, 3) + "," + sheet.Raw(39, 4) + "," + sheet.Raw(39, 5));
                            SetCell(39, 1, "=A40*10"); grid.ClearSelection(); grid.CurrentCell = Cell(1, 39); FillToNeighborEnd();
                            log.AppendLine("ダブルクリック: B41=" + sheet.Raw(40, 1) + " B42=" + (sheet.Raw(41, 1) ?? "空") + " → " + sheet.Display(40, 1));
                            log.AppendLine("戻す前の履歴の増加=" + (undo.Count - u00));
                            while (undo.Count > u00) DoUndo();
                            log.AppendLine("後始末: A40=" + (sheet.Raw(39, 0) ?? "空") + " C40=" + (sheet.Raw(39, 2) ?? "空"));
                            grid.FirstDisplayedScrollingRowIndex = 0;
                        }
                        {
                            // xlsx の書き出しと読み戻し
                            string xf = Path.Combine(Path.GetTempPath(), "yuuri_test_roundtrip.xlsx");
                            SetCell(9, 6, "'=文字"); SetCell(10, 6, "00123"); SetCell(11, 6, "1234567890123456789"); SetCell(12, 6, "25%"); SetCell(13, 6, "=CONCAT(A2,\"x\")"); SetCell(14, 6, "TRUE");
                            grid.ClearSelection(); grid.CurrentCell = Cell(6, 9); FormatFont("MS Gothic", 16f); Format(3, unchecked((int)0xFFE53935));
                            grid.ClearSelection(); grid.CurrentCell = Cell(7, 9); SelectRect(9, 7, 11, 8); Border("all"); Border("thick");
                            SetCell(16, 6, "=CONCAT(A2:A3)");
                            SaveXlsx(xf);
                            Dictionary<long, string> xc; Dictionary<long, CellFmt> xfm; Dictionary<int, double> xw; int xr, xcc;
                            LoadXlsx(xf, out xc, out xfm, out xw, out xr, out xcc);
                            int same = 0, diff = 0; StringBuilder dl = new StringBuilder();
                            foreach (KeyValuePair<long, string> kv in sheet.Cells)
                            {
                                string o; xc.TryGetValue(kv.Key, out o);
                                if (o == kv.Value) same++; else { diff++; if (dl.Length < 300) dl.Append(Sheet.ColName(Sheet.KeyC(kv.Key)) + (Sheet.KeyR(kv.Key) + 1) + "[" + kv.Value + "→" + o + "] "); }
                            }
                            int fs2 = 0, fd = 0;
                            HashSet<long> fk = new HashSet<long>(fmts.Keys); foreach (long k in xfm.Keys) fk.Add(k);
                            foreach (long k in fk)
                            {
                                CellFmt a = GetFmt(Sheet.KeyR(k), Sheet.KeyC(k)), b; xfm.TryGetValue(k, out b);
                                int ea = EffectiveBorder(Sheet.KeyR(k), Sheet.KeyC(k));
                                bool ok = (a == null ? 0 : a.Fg) == (b == null ? 0 : b.Fg) && (a == null ? 0 : a.Bg) == (b == null ? 0 : b.Bg) && (a != null && a.B) == (b != null && b.B)
                                    && (a != null && a.I) == (b != null && b.I) && (a != null && a.U) == (b != null && b.U) && (a == null ? null : a.Fn) == (b == null ? null : b.Fn) && (a == null ? 0 : a.Sz) == (b == null ? 0 : b.Sz);
                                if (ok) fs2++; else fd++;
                            }
                            log.AppendLine("xlsx 往復: 値 一致=" + same + " 不一致=" + diff + " " + dl + "| 書式 一致=" + fs2 + " 不一致=" + fd + " 列幅=" + xw.Count + " 大きさ=" + (new FileInfo(xf).Length) + "B");
                            File.Copy(xf, Path.Combine(Path.GetDirectoryName(Application.ExecutablePath), "shot-test.xlsx"), true);
                            File.Delete(xf);
                            for (int i = 0; i < 11; i++) DoUndo();
                        }
                        ToggleGrid(false);
                        log.AppendLine("枠線を隠す: 線=" + grid.CellBorderStyle + " ボタン=" + gridBtn.Checked + " メニュー=" + miGrid.Checked);
                        ToggleDark(false); log.AppendLine("ダーク中も非表示のまま: 線=" + grid.CellBorderStyle); ToggleDark(false);
                        ToggleGrid(false);
                        log.AppendLine("枠線を戻す: 線=" + grid.CellBorderStyle + " ボタン=" + gridBtn.Checked + " メニュー=" + miGrid.Checked);
                        ToggleDark(false);
                        log.AppendLine("ダーク: 背景=" + grid.DefaultCellStyle.BackColor.R + " 文字=" + grid.DefaultCellStyle.ForeColor.R + " フォント=" + grid.Font.Name + " ボタン=" + darkBtn.Checked + " メニュー=" + miDark.Checked + " 描画=" + ToolStripManager.Renderer.GetType().Name);
                        ToggleDark(false);
                        log.AppendLine("通常に戻す: 背景=" + grid.DefaultCellStyle.BackColor.R + " フォント=" + grid.Font.Name + " ボタン=" + darkBtn.Checked + " 設定ファイル=" + File.Exists(SettingsPath));
                        grid.ClearSelection(); grid.CurrentCell = Cell(0, 0); UpdateStatus(); string cs1 = stChars.Text;
                        SelectRect(0, 0, 4, 0); string cs2 = stChars.Text;
                        long qc, qn; int qce, qli; CountRange(0, 0, int.MaxValue, int.MaxValue, out qc, out qn, out qce, out qli);
                        log.AppendLine("文字数: A1=[" + cs1 + "] A1:A5=[" + cs2 + "] 全体=" + qc + " 空白除く=" + qn + " セル=" + qce + " 行=" + qli);
                        grid.ClearSelection(); grid.CurrentCell = Cell(0, 5); FormatFont("MS Mincho", 20f);
                        log.AppendLine("フォント A6: " + GetFmt(5, 0).Fn + " " + GetFmt(5, 0).Sz + "pt 行高=" + (rowTall.ContainsKey(5) ? rowTall[5] : 0) + " 通常=" + rowH + " 欄=[" + fontBox.Text + "/" + sizeBox.Text + "]");
                        grid.CurrentCell = Cell(0, 1); log.AppendLine("A2 に移動 → 欄=[" + fontBox.Text + "/" + sizeBox.Text + "]");
                        string ferr; RunMacro("Sub Fo()\n Range(\"B6\").Font.Name = \"MS Gothic\"\n Range(\"B6\").Font.Size = 14\n Range(\"C6\").Value = Range(\"B6\").Font.Size\nEnd Sub", "Fo", out ferr);
                        log.AppendLine("マクロ フォント err=" + ferr + " B6=" + GetFmt(5, 1).Fn + "/" + GetFmt(5, 1).Sz + " C6=" + sheet.Raw(5, 2)); DoUndo();
                        SetZoom(125); log.AppendLine("倍率 125% → 表示=" + zoomLabel.Text + " A6 行高=" + rowTall[5]); SetZoom(100);
                        grid.CurrentCell = Cell(0, 0); FindNext("口", false); string f1 = nameBox.Text; FindAgain(true); string f2 = nameBox.Text; FindAgain(false); string f3 = nameBox.Text; FindAgain(false);
                        log.AppendLine("検索 口: 次=" + f1 + " F3=" + f2 + " Shift+F3=" + f3 + " さらに前=" + nameBox.Text + " (" + stMsg.Text + ") 戻るボタン=" + undoBtn.Enabled);
                        miFreeze.Checked = true; ApplyFreeze(); bool fz = freezeBtn.Checked; miFreeze.Checked = false; ApplyFreeze(); log.AppendLine("固定ボタン=" + fz + "→" + freezeBtn.Checked);
                        bool u0 = undoBtn.Enabled, r0 = redoBtn.Enabled; DoUndo(); bool u1 = undoBtn.Enabled, r1 = redoBtn.Enabled; DoRedo();
                        log.AppendLine("戻る/進むボタン: 操作後 戻る=" + u0 + " 進む=" + r0 + " → 戻った後 進む=" + r1 + " → 進んだ後 進む=" + redoBtn.Enabled + " ヘルプ=" + HelpPages.Length + "ページ");
                        grid.ClearSelection(); grid.CurrentCell = Cell(1, 1); SelectRect(1, 1, 4, 3);
                        Border("all");
                        log.AppendLine("格子 B2:D5 → B2=" + GetFmt(1, 1).Bd + " D5=" + GetFmt(4, 3).Bd + " 上隣B1=" + GetFmt(0, 1).Bd + " 左隣A2=" + GetFmt(1, 0).Bd);
                        Border("thick");
                        log.AppendLine("太い外枠 → D5=" + GetFmt(4, 3).Bd + " B1=" + GetFmt(0, 1).Bd + " A3=" + GetFmt(2, 0).Bd + " C3=" + GetFmt(2, 2).Bd);
                        Border("none");
                        log.AppendLine("枠なし → C3=" + (GetFmt(2, 2) == null ? 0 : GetFmt(2, 2).Bd) + " B1=" + GetFmt(0, 1).Bd + " A2=" + (GetFmt(1, 0) == null ? 0 : GetFmt(1, 0).Bd));
                        DoUndo(); log.AppendLine("元に戻す → D5=" + GetFmt(4, 3).Bd);
                        string berr; RunMacro("Sub Bd()\n Range(\"G2:H3\").SetBorder(\"all\")\n Range(\"G2:H3\").SetBorder \"thick\"\nEnd Sub", "Bd", out berr);
                        log.AppendLine("マクロ罫線 err=" + berr + " H3=" + (GetFmt(2, 7) == null ? 0 : GetFmt(2, 7).Bd) + " G2=" + (GetFmt(1, 6) == null ? 0 : GetFmt(1, 6).Bd)); DoUndo();
                        grid.ClearSelection(); grid.CurrentCell = Cell(0, 0);
                        log.AppendLine("A1=" + sheet.Raw(0, 0) + " lang0=" + RowLang(0) + " undo=" + undo.Count);
                        SetZoom(130); log.AppendLine("zoom=" + zoomLabel.Text + " 列幅=" + grid.Columns[0].Width);
                        grid.ClearSelection(); grid.CurrentCell = Cell(0, 0); grid.CurrentCell = Cell(1, 8);
                        string tmp = png + ".csv"; path = tmp; Save(false);
                        log.AppendLine("fmtファイル=" + File.Exists(tmp + ".fmt") + " 再読込=" + LoadFmt(tmp).Count + " A6.Fg=" + GetFmt(5, 0).Fg.ToString("X8") + " 再読込A6.Fg=" + LoadFmt(tmp)[Sheet.Key(5, 0)].Fg.ToString("X8"));
                        File.Delete(tmp + ".fmt");
                        log.AppendLine("保存=" + (File.ReadAllText(tmp) == File.ReadAllText(tmp.Replace(png + ".csv", "sample.csv")) ? "同一" : "差分あり"));
                        File.Delete(tmp);
                        string py = png + ".py";
                        string pySrc = "import os, sys\n\ndef add(a, b, c=0):\n\treturn a + b, c  # タプルを返す\n\n=== 区切り ===\n'single'\nprint(add(1, 2), \"x,y\", [1, 2, 3])\n";
                        File.WriteAllText(py, pySrc, new UTF8Encoding(false));
                        OpenFile(py);
                        int tu, tc; sheet.Used(out tu, out tc);
                        log.AppendLine("py: 行=" + (tu + 1) + " 使用列=" + (tc + 1) + " A1=[" + sheet.Raw(0, 0) + "] A8=[" + sheet.Raw(7, 0) + "] A6表示=[" + sheet.Display(5, 0) + "] A列幅=" + grid.Columns[0].Width + " msg=" + stMsg.Text);
                        SetCell(8, 0, "x = [i for i in range(10) if i % 2 == 0 and i > 2]  # 長い行を足すと幅が広がる");
                        log.AppendLine("追記後 A列幅=" + grid.Columns[0].Width);
                        DoUndo();
                        Save(false);
                        log.AppendLine("py 保存=" + (File.ReadAllText(py) == pySrc ? "元と同一" : "差分あり: " + File.ReadAllText(py).Replace("\n", "\\n")));
                        File.Delete(py); if (File.Exists(py + ".fmt")) File.Delete(py + ".fmt");
int w0 = (int)(88 * scale);
                        grid.Columns[1].Width = 300; grid.Columns[3].Width = 40; SetZoom(140); miFreeze.Checked = true; ApplyFreeze(); SetCell(2, 2, "x");
                        log.AppendLine("新規作成の前: A=" + grid.Columns[0].Width + " B=" + grid.Columns[1].Width + " D=" + grid.Columns[3].Width + " 倍率=" + zoom + " 固定=" + miFreeze.Checked);
                        NewDoc();
                        log.AppendLine("新規作成の後: A=" + grid.Columns[0].Width + " B=" + grid.Columns[1].Width + " D=" + grid.Columns[3].Width + " (既定 " + w0 + ") 倍率=" + zoom + " 固定=" + miFreeze.Checked + " セル数=" + sheet.Cells.Count + " 書式数=" + fmts.Count + " 戻る=" + undoBtn.Enabled + " 進む=" + redoBtn.Enabled + " タイトル=" + Text);
                        log.AppendLine("既定の大きさ=" + rows + "x" + cols + " 用意済みの行=" + grid.RowCount + " 列=" + grid.ColumnCount);
                        grid.CurrentCell = Cell(0, grid.RowCount - 1); Application.DoEvents();
                        log.AppendLine("末尾の行へ移動 → 用意済みの行=" + grid.RowCount);
                        grid.FirstDisplayedScrollingRowIndex = grid.RowCount - 5; Application.DoEvents();
                        log.AppendLine("末尾までスクロール → 用意済みの行=" + grid.RowCount);
                        SetCell(40000, 3, "遠くの行"); log.AppendLine("D40001 に入力 → 用意済みの行=" + grid.RowCount); DoUndo();
                        nameBox.Text = "B60000"; Name_KeyDown(nameBox, new KeyEventArgs(Keys.Enter)); log.AppendLine("B60000 へジャンプ → " + nameBox.Text + " 用意済みの行=" + grid.RowCount);
                        grid.CurrentCell = Cell(0, 0);
                        System.Diagnostics.Stopwatch sw = System.Diagnostics.Stopwatch.StartNew();
                        grid.CurrentCell = Cell(1, 0); OnCmdKey(Keys.Control | Keys.Space);
                        int q1, q2, q3, q4; SelBounds(out q1, out q2, out q3, out q4);
                        log.AppendLine("列選択=" + (q1 + 1) + ".." + (q3 + 1) + " 行 big=" + bigSel + " 実選択セル=" + grid.GetCellCount(DataGridViewElementStates.Selected) + " " + sw.ElapsedMilliseconds + "ms");
                        sw.Restart(); Format(0, 0); log.AppendLine("列全体を太字 書式数=" + fmts.Count + " " + sw.ElapsedMilliseconds + "ms"); DoUndo();
                        sw.Restart(); grid.CurrentCell = Cell(2, 0); OnCmdKey(Keys.Control | Keys.Shift | Keys.Down); SelBounds(out q1, out q2, out q3, out q4);
                        log.AppendLine("Ctrl+Shift+↓ 空列=" + (q1 + 1) + ".." + (q3 + 1) + " アクティブ=" + nameBox.Text + " " + sw.ElapsedMilliseconds + "ms");
                        grid.CurrentCell = Cell(0, 65535); SetCell(65535, 0, "=ROW_TEST"); SetCell(65535, 0, "最終行");
                        log.AppendLine("A65536=" + sheet.Raw(65535, 0)); SetCell(65535, 0, null);
                        log.AppendLine("5x50 → " + (ApplySize(5, 50, false) ?? "OK"));
                        log.AppendLine("200000x120 → " + (ApplySize(200000, 120, false) ?? "OK") + " grid=" + grid.RowCount + "x" + grid.ColumnCount);
                        log.AppendLine("2000000 行 → " + (ApplySize(2000000, 100, false) ?? "OK"));
                        log.AppendLine("上限 5 行 → " + (ApplySize(8, 100, false) ?? "OK"));
                        string before = path; defRows = 5; OpenFile("sample.csv");
                        log.AppendLine("上限5行で sample.csv(8行) を開く → " + (path == before ? "開かずに中止" : "開いた"));
                        log.AppendLine("既定に戻す → " + (ApplySize(65536, 256, false) ?? "OK") + " 設定ファイル=" + File.Exists(SettingsPath));
                        sw.Restart(); SetZoom(150); long z1 = sw.ElapsedMilliseconds;
                        int hWant = grid.Font.Height + (int)(5 * scale);
                        log.AppendLine("拡大 150%=" + z1 + "ms 行高 想定=" + hWant + " 2行目=" + grid.GetRowDisplayRectangle(1, false).Height + " 用意済みの行=" + grid.RowCount + " 表示行数=" + grid.DisplayedRowCount(false) + " 現在セル=" + nameBox.Text);
                        grid.CurrentCell = Cell(0, rows - 1); long hc0 = heightCalls; sw.Restart(); log.AppendLine("末尾へ移動 先頭表示行=" + (grid.FirstDisplayedScrollingRowIndex + 1) + " 表示行数=" + grid.DisplayedRowCount(false) + " " + sw.ElapsedMilliseconds + "ms 高さ問い合わせ=" + (heightCalls - hc0));
                        sw.Restart(); hc0 = heightCalls; grid.Refresh(); log.AppendLine("再描画=" + sw.ElapsedMilliseconds + "ms 高さ問い合わせ=" + (heightCalls - hc0));
                        grid.CurrentCell = Cell(0, 0);
                        sw.Restart(); SetZoom(100); log.AppendLine("100% に戻す=" + sw.ElapsedMilliseconds + "ms 行高=" + grid.GetRowDisplayRectangle(1, false).Height + " 表示行数=" + grid.DisplayedRowCount(false) + " メモリ=" + (GC.GetTotalMemory(true) / 1048576) + "MB 最終列=" + grid.Columns[grid.ColumnCount - 1].HeaderText);
                        log.AppendLine("判定: py=" + LooksLikeCode("def f(a, b):\n    return a, b") + " c=" + LooksLikeCode("#include <stdio.h>\nint main() { return 0; }") + " html=" + LooksLikeCode("<p>a, b</p>") + " 表=" + LooksLikeCode("品名\t単価\nりんご\t120") + " 文=" + LooksLikeCode("こんにちは, 世界"));
                        modified = false;
                    }
                    catch (Exception ex) { log.AppendLine("EXCEPTION " + ex); }
                    Application.DoEvents();
                    using (Bitmap bmp = new Bitmap(Width, Height)) { DrawToBitmap(bmp, new Rectangle(0, 0, Width, Height)); bmp.Save(png); }
                    try { if (!string.IsNullOrEmpty(savedClip)) Clipboard.SetText(savedClip); else Clipboard.Clear(); } catch (Exception) { }
                    File.WriteAllText(png + ".txt", log.ToString(), new UTF8Encoding(false));
                    modified = false; Close();
                };
                tm.Start();
            };
        }

        // ---- メニュー
        ToolStripMenuItem Mi(string text, EventHandler h, Keys shortcut, string display)
        {
            ToolStripMenuItem m = new ToolStripMenuItem(text, null, h);
            if (shortcut != Keys.None) m.ShortcutKeys = shortcut;
            if (display != null) m.ShortcutKeyDisplayString = display;
            return m;
        }
        ToolStripMenuItem Mi(string text, EventHandler h) { return Mi(text, h, Keys.None, null); }
        MenuStrip BuildMenu()
        {
            MenuStrip ms = new MenuStrip();
            ToolStripMenuItem f = new ToolStripMenuItem(L.T("ファイル(&F)"));
            f.DropDownItems.Add(Mi(L.T("新規作成(&N)"), delegate { if (ConfirmDiscard()) NewDoc(); }, Keys.Control | Keys.N, null));
            f.DropDownItems.Add(Mi(L.T("開く(&O)..."), delegate { OpenDialog(); }, Keys.Control | Keys.O, null));
            f.DropDownItems.Add(Mi(L.T("上書き保存(&S)"), delegate { Save(false); }, Keys.Control | Keys.S, null));
            f.DropDownItems.Add(Mi(L.T("名前を付けて保存(&A)..."), delegate { Save(true); }, Keys.Control | Keys.Shift | Keys.S, null));
            f.DropDownItems.Add(new ToolStripSeparator());
            f.DropDownItems.Add(Mi(L.T("終了(&X)"), delegate { Close(); }));

            ToolStripMenuItem e = new ToolStripMenuItem(L.T("編集(&E)"));
            e.DropDownItems.Add(Mi(L.T("元に戻す(&U)"), delegate { DoUndo(); }, Keys.None, "Ctrl+Z"));
            e.DropDownItems.Add(Mi(L.T("やり直し(&R)"), delegate { DoRedo(); }, Keys.None, "Ctrl+Y"));
            e.DropDownItems.Add(new ToolStripSeparator());
            e.DropDownItems.Add(Mi(L.T("切り取り(&T)"), delegate { Copy(true); }, Keys.None, "Ctrl+X"));
            e.DropDownItems.Add(Mi(L.T("コピー(&C)"), delegate { Copy(false); }, Keys.None, "Ctrl+C"));
            e.DropDownItems.Add(Mi(L.T("貼り付け(&P)"), delegate { Paste(); }, Keys.None, "Ctrl+V"));
            e.DropDownItems.Add(Mi(L.T("クリア(&L)"), delegate { ClearSel(); }, Keys.None, "Delete"));
            e.DropDownItems.Add(new ToolStripSeparator());
            e.DropDownItems.Add(Mi(L.T("下方向へコピー(&D)"), delegate { Fill(true); }, Keys.None, "Ctrl+D"));
            e.DropDownItems.Add(Mi(L.T("右方向へコピー(&I)"), delegate { Fill(false); }, Keys.None, "Ctrl+R"));
            e.DropDownItems.Add(new ToolStripSeparator());
            e.DropDownItems.Add(Mi(L.T("検索と置換(&F)..."), delegate { ShowFind(); }, Keys.Control | Keys.F, null));

            ToolStripMenuItem r = new ToolStripMenuItem(L.T("行と列(&R)"));
            r.DropDownItems.Add(Mi(L.T("行を挿入"), delegate { Structure(true, true); }));
            r.DropDownItems.Add(Mi(L.T("行を削除"), delegate { Structure(true, false); }));
            r.DropDownItems.Add(Mi(L.T("列を挿入"), delegate { Structure(false, true); }));
            r.DropDownItems.Add(Mi(L.T("列を削除"), delegate { Structure(false, false); }));
            r.DropDownItems.Add(new ToolStripSeparator());
            r.DropDownItems.Add(Mi(L.T("列を 10 列追加"), delegate { GrowCols(10); }));
            r.DropDownItems.Add(new ToolStripSeparator());
            r.DropDownItems.Add(Mi(L.T("行数の上限と列数の設定..."), delegate { ShowSizeDialog(); }));

            ToolStripMenuItem d = new ToolStripMenuItem(L.T("データ(&D)"));
            d.DropDownItems.Add(Mi(L.T("昇順で並べ替え"), delegate { SortRows(true); }));
            d.DropDownItems.Add(Mi(L.T("降順で並べ替え"), delegate { SortRows(false); }));
            miHeader = Mi(L.T("先頭行を見出しとして扱う"), delegate { miHeader.Checked = !miHeader.Checked; });
            miHeader.Checked = true;
            d.DropDownItems.Add(miHeader);
            d.DropDownItems.Add(new ToolStripSeparator());
            d.DropDownItems.Add(Mi(L.T("文字数カウント..."), delegate { ShowCount(); }));

            ToolStripMenuItem v = new ToolStripMenuItem(L.T("表示(&V)"));
            miFreeze = Mi(L.T("先頭行を固定"), delegate { miFreeze.Checked = !miFreeze.Checked; ApplyFreeze(); });
            v.DropDownItems.Add(miFreeze);
            v.DropDownItems.Add(Mi(L.T("列幅を自動調整"), delegate { grid.AutoResizeColumns(DataGridViewAutoSizeColumnsMode.DisplayedCells); }));
            v.DropDownItems.Add(new ToolStripSeparator());
            v.DropDownItems.Add(Mi(L.T("拡大"), delegate { Zoom(1); }, Keys.None, L.T("Ctrl+ホイール上")));
            v.DropDownItems.Add(Mi(L.T("縮小"), delegate { Zoom(-1); }, Keys.None, L.T("Ctrl+ホイール下")));
            v.DropDownItems.Add(Mi(L.T("100% に戻す"), delegate { SetZoom(100); }));
            v.DropDownItems.Add(new ToolStripSeparator());
            miCode = Mi(L.T("コードを自動で色分け (HTML / Python / C)"), delegate { codeColor = !codeColor; miCode.Checked = codeColor; grid.Invalidate(); AutoFitCode(); });
            miCode.Checked = true;
            v.DropDownItems.Add(miCode);
            miDark = Mi(L.T("ダークモード (黒い画面)"), delegate { ToggleDark(true); });
            v.DropDownItems.Add(miDark);
            miGrid = Mi(L.T("枠線を表示"), delegate { ToggleGrid(true); });
            miGrid.Checked = true;
            v.DropDownItems.Add(miGrid);
            v.DropDownItems.Add(new ToolStripSeparator());
            ToolStripMenuItem lang = new ToolStripMenuItem("言語 / Language");
            ToolStripMenuItem lja = new ToolStripMenuItem("日本語"), len = new ToolStripMenuItem("English");
            lja.Checked = !L.En; len.Checked = L.En;
            EventHandler pick = delegate(object o, EventArgs ea)
            {
                langSetting = o == len ? "en" : "ja";
                SaveSettings();
                lja.Checked = langSetting == "ja"; len.Checked = langSetting == "en";
                MessageBox.Show(this, "ゆうりちゃんエディタを起動し直すと、表示の言語が切り替わります。\nRestart Yuuri-chan Editor to apply the language.", App, MessageBoxButtons.OK, MessageBoxIcon.Information);
            };
            lja.Click += pick; len.Click += pick;
            lang.DropDownItems.Add(lja); lang.DropDownItems.Add(len);
            v.DropDownItems.Add(lang);

            ToolStripMenuItem h = new ToolStripMenuItem(L.T("ヘルプ(&H)"));
            h.DropDownItems.Add(Mi(L.T("使える関数"), delegate
            {
                MessageBox.Show(this,
                    L.T("数式は = で始めます。例: =SUM(B2:B10)*1.1\n\n") +
                    L.T("集計: SUM AVERAGE MIN MAX MEDIAN PRODUCT COUNT COUNTA COUNTIF SUMIF\n") +
                    L.T("条件: IF AND OR NOT IFERROR\n") +
                    L.T("数値: ROUND ROUNDUP ROUNDDOWN INT ABS SQRT POWER MOD PI\n") +
                    L.T("文字列: LEN LEFT RIGHT MID UPPER LOWER TRIM CONCAT SUBSTITUTE FIND VALUE\n") +
                    L.T("検索: VLOOKUP\n日付: TODAY NOW\n\n") +
                    L.T("演算子: + - * / ^ %  &(連結)  = <> < > <= >=\n") +
                    L.T("$A$1 のような絶対参照も使えます。"), App + L.T(" - 使える関数"), MessageBoxButtons.OK, MessageBoxIcon.Information);
            }, Keys.F1, null));
            h.DropDownItems.Add(Mi(L.T("使い方(&H)"), delegate { ShowHelp(); }));
            h.DropDownItems.Add(Mi(L.T("ショートカット一覧"), delegate { ShowShortcuts(); }));
            h.DropDownItems.Add(Mi(L.T("バージョン情報"), delegate
            {
                MessageBox.Show(this, App + L.T(" 1.0\n\nCSV / TSV を編集できる表計算エディタです。\n数式はそのまま CSV に保存されます。"), App, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }));

            ToolStripMenuItem m = new ToolStripMenuItem(L.T("マクロ(&M)"));
            miRec = Mi(L.T("マクロの記録 開始/終了(&R)"), delegate { ToggleRecord(); });
            m.DropDownItems.Add(miRec);
            m.DropDownItems.Add(Mi(L.T("マクロの実行(&M)..."), delegate { ShowRunMacro(); }, Keys.None, "Alt+F8"));
            m.DropDownItems.Add(Mi(L.T("マクロの編集(&E)..."), delegate { ShowMacroEditor(); }, Keys.None, "Alt+F11"));
            ms.Items.AddRange(new ToolStripItem[] { f, e, r, d, v, m, h });

            ContextMenuStrip cm = new ContextMenuStrip();
            cm.Items.Add(Mi(L.T("切り取り"), delegate { Copy(true); }));
            cm.Items.Add(Mi(L.T("コピー"), delegate { Copy(false); }));
            cm.Items.Add(Mi(L.T("貼り付け"), delegate { Paste(); }));
            cm.Items.Add(Mi(L.T("クリア"), delegate { ClearSel(); }));
            cm.Items.Add(new ToolStripSeparator());
            cm.Items.Add(Mi(L.T("行を挿入"), delegate { Structure(true, true); }));
            cm.Items.Add(Mi(L.T("行を削除"), delegate { Structure(true, false); }));
            cm.Items.Add(Mi(L.T("列を挿入"), delegate { Structure(false, true); }));
            cm.Items.Add(Mi(L.T("列を削除"), delegate { Structure(false, false); }));
            cm.Items.Add(new ToolStripSeparator());
            cm.Items.Add(Mi(L.T("昇順で並べ替え"), delegate { SortRows(true); }));
            cm.Items.Add(Mi(L.T("降順で並べ替え"), delegate { SortRows(false); }));
            grid.ContextMenuStrip = cm;
            return ms;
        }

        // ---- グリッド
        void BuildGrid()
        {
            int cr = grid.CurrentCell != null ? grid.CurrentCell.RowIndex : 0, cc = grid.CurrentCell != null ? grid.CurrentCell.ColumnIndex : 0;
            // 行数も列数も変わらないとき (拡大縮小など) は、行を作り直さず高さだけ更新する。行の作り直しは数万行だと 0.3 秒ほどかかるため
            bool keep = rows > 0 && grid.RowCount > 0 && builtRows == rows && builtCols == cols && grid.ColumnCount == cols;
            builtRows = rows; builtCols = cols;
            if (!keep) grid.RowCount = 0;
            grid.Font = new Font(BaseFont, fontSize);
            foreach (Font f in fontCache.Values) f.Dispose();
            fontCache.Clear();
            foreach (Font f in cellFonts.Values) f.Dispose();
            cellFonts.Clear();
            if (monoFont != null) monoFont.Dispose();
            monoFont = new Font("MS Gothic", fontSize);
            int h = grid.Font.Height + (int)(5 * scale);
            grid.RowTemplate.Height = h; rowH = h;
            grid.ColumnHeadersHeight = h + 2;
            grid.RowHeadersWidth = TextRenderer.MeasureText(new string('0', Math.Max(4, rows.ToString().Length)), grid.Font).Width + (int)(30 * scale);
            if (keep)
            {
                rowH = h;
                RebuildRowHeights(true);
                EnsureRows(StartRows() - 1);
                grid.Invalidate();
                SyncBar();
                return;
            }
            while (grid.ColumnCount > cols) grid.Columns.RemoveAt(grid.ColumnCount - 1);
            if (grid.ColumnCount < cols)
            {
                List<DataGridViewColumn> add = new List<DataGridViewColumn>();
                for (int i = grid.ColumnCount; i < cols; i++)
                {
                    DataGridViewTextBoxColumn col = new DataGridViewTextBoxColumn();
                    col.HeaderText = Sheet.ColName(i);
                    col.Width = (int)(88 * scale * zoom / 100f);
                    col.SortMode = DataGridViewColumnSortMode.NotSortable;
                    col.FillWeight = 1;
                    add.Add(col);
                }
                grid.Columns.AddRange(add.ToArray());
            }
            grid.RowCount = StartRows();
            RebuildRowHeights(false);
            ApplyFreeze();
            if (cr < rows && cc < cols) grid.CurrentCell = Cell(cc, cr);
            SyncBar();
        }
        // 最初に用意する行数。上限 (rows) まで一度に作ると起動が遅くなるので、データのある範囲 + 余白だけにする
        int StartRows()
        {
            int ur, uc; sheet.Used(out ur, out uc);
            return Math.Min(rows, Math.Max(ur + 1 + 300, 500));
        }
        // r 行目 (0 始まり) が表に存在するようにする。スクロールや移動で末尾に近づいたときにも呼ぶ
        internal void EnsureRows(int r)
        {
            if (r < grid.RowCount || grid.RowCount >= rows || grid.ColumnCount == 0) return;
            grid.RowCount = Math.Min(rows, Math.Max(r + 300, grid.RowCount * 2));
        }
        internal DataGridViewCell Cell(int c, int r) { EnsureRows(r); return grid.Rows[r].Cells[c]; }
        // セルの移動やスクロールの処理中に行数を変えると表が受け付けないので、処理が終わってから増やす
        bool growPending;
        void GrowSoon()
        {
            if (growPending || !IsHandleCreated || grid.RowCount >= rows) return;
            growPending = true;
            BeginInvoke((MethodInvoker)delegate { growPending = false; GrowIfNearEnd(); });
        }
        void GrowIfNearEnd()
        {
            if (grid.RowCount >= rows || grid.RowCount == 0) return;
            int last = Math.Max(grid.CurrentCell != null ? grid.CurrentCell.RowIndex : 0,
                grid.FirstDisplayedScrollingRowIndex + grid.DisplayedRowCount(true));
            if (last >= grid.RowCount - 60) EnsureRows(last + 60);
        }
        void ApplyFreeze()
        {
            bool on = miFreeze != null && miFreeze.Checked;
            if (grid.RowCount > 0) grid.Rows[0].Frozen = on;
            if (freezeBtn != null) freezeBtn.Checked = on;
        }
        void Zoom(int d) { SetZoom(zoom + d * 10); }
        void SetZoom(int z)
        {
            z = Math.Max(50, Math.Min(300, z));
            if (z == zoom) return;
            grid.EndEdit();
            int fr = grid.FirstDisplayedScrollingRowIndex, fc = grid.FirstDisplayedScrollingColumnIndex;
            int kr = grid.CurrentCell != null ? grid.CurrentCell.RowIndex : 0, kc = grid.CurrentCell != null ? grid.CurrentCell.ColumnIndex : 0;
            double ratio = (double)z / zoom;
            zoom = z; fontSize = 10f * z / 100f;
            foreach (DataGridViewColumn col in grid.Columns) col.Width = Math.Max(20, (int)Math.Round(col.Width * ratio));
            BuildGrid();
            if (grid.CurrentCell == null && kr < rows && kc < cols) grid.CurrentCell = Cell(kc, kr);
            try
            {
                if (fr > 0) grid.FirstDisplayedScrollingRowIndex = fr;
                if (fc > 0) grid.FirstDisplayedScrollingColumnIndex = fc;
            }
            catch (Exception) { }
            AutoFitCode();
            zoomLabel.Text = zoom + "%";
            Msg(L.T("表示倍率: ") + zoom + "%");
        }

        // ---- 書式
        internal CellFmt GetFmt(int r, int c) { CellFmt f; return fmts.TryGetValue(Sheet.Key(r, c), out f) ? f : null; }
        internal void PutFmt(int r, int c, CellFmt f) { if (f == null || f.IsEmpty) fmts.Remove(Sheet.Key(r, c)); else fmts[Sheet.Key(r, c)] = f; }
        Font StyleFont(int st)
        {
            Font f;
            if (!fontCache.TryGetValue(st, out f)) { f = new Font(grid.Font, (FontStyle)st); fontCache[st] = f; }
            return f;
        }
        static Color Blend(Color a, Color b) { return Color.FromArgb((a.R * 11 + b.R * 9) / 20, (a.G * 11 + b.G * 9) / 20, (a.B * 11 + b.B * 9) / 20); }
        // what: 0=太字 1=斜体 2=下線 3=文字色 4=塗りつぶし 5=書式クリア
        void Format(int what, int color)
        {
            if (grid.IsCurrentCellInEditMode) grid.EndEdit();
            int r1, c1, r2, c2;
            if (!SelBounds(out r1, out c1, out r2, out c2)) return;
            CellFmt cur = GetFmt(grid.CurrentCell.RowIndex, grid.CurrentCell.ColumnIndex) ?? new CellFmt();
            bool on = what == 0 ? !cur.B : what == 1 ? !cur.I : !cur.U;
            if (recording) RecordFormat(what, color, on, r1, c1, r2, c2);
            List<FChange> fch = new List<FChange>();
            for (int r = r1; r <= r2; r++)
                for (int c = c1; c <= c2; c++)
                {
                    CellFmt o = GetFmt(r, c), n = o == null ? new CellFmt() : o.Clone();
                    switch (what)
                    {
                        case 0: n.B = on; break;
                        case 1: n.I = on; break;
                        case 2: n.U = on; break;
                        case 3: n.Fg = color; break;
                        case 4: n.Bg = color; break;
                        default: n = null; break;
                    }
                    FChange x = new FChange(); x.R = r; x.C = c; x.Old = o; x.New = n;
                    fch.Add(x);
                }
            if (what == 5)
            {
                // 周囲のセルが持っている上・左の線も含めて消す
                Dictionary<long, FChange> byKey = new Dictionary<long, FChange>();
                foreach (FChange x in fch) byKey[Sheet.Key(x.R, x.C)] = x;
                foreach (FChange x in BorderChanges(r1, c1, r2, c2, "none"))
                {
                    FChange y;
                    if (byKey.TryGetValue(Sheet.Key(x.R, x.C), out y)) continue;   // 範囲内のセルは丸ごと消える
                    fch.Add(x);
                }
            }
            Apply(new List<Change>(), fch);
        }
        // 辺 1 本を設定する。side は CellFmt.T/Bo/L/R。上と左は隣のセルの下・右として記録する
        void SetEdge(Dictionary<long, CellFmt> work, int r, int c, int side, bool on, bool thick)
        {
            if (side == CellFmt.T && r > 0) { r--; side = CellFmt.Bo; }
            else if (side == CellFmt.L && c > 0) { c--; side = CellFmt.R; }
            if (!InGrid(r, c)) return;
            long k = Sheet.Key(r, c);
            CellFmt f;
            if (!work.TryGetValue(k, out f)) { CellFmt o = GetFmt(r, c); f = o == null ? new CellFmt() : o.Clone(); work[k] = f; }
            int tb = side << 4;
            f.Bd &= ~(side | tb);
            if (on) f.Bd |= side | (thick ? tb : 0);
        }
        // そのセルの 4 辺の罫線。上と左は隣のセルが持っている分も合わせて返す
        int EffectiveBorder(int r, int c)
        {
            CellFmt f = GetFmt(r, c);
            int bd = f == null ? 0 : f.Bd;
            if (r > 0) { CellFmt a = GetFmt(r - 1, c); if (a != null && (a.Bd & CellFmt.Bo) != 0) bd |= CellFmt.T | ((a.Bd & 32) != 0 ? 16 : 0); }
            if (c > 0) { CellFmt l = GetFmt(r, c - 1); if (l != null && (l.Bd & CellFmt.R) != 0) bd |= CellFmt.L | ((l.Bd & 128) != 0 ? 64 : 0); }
            return bd;
        }
        List<FChange> WorkToChanges(Dictionary<long, CellFmt> work)
        {
            List<FChange> fch = new List<FChange>();
            foreach (KeyValuePair<long, CellFmt> kv in work)
            {
                FChange x = new FChange(); x.R = Sheet.KeyR(kv.Key); x.C = Sheet.KeyC(kv.Key); x.Old = GetFmt(x.R, x.C); x.New = kv.Value;
                fch.Add(x);
            }
            return fch;
        }
        static bool SameClip(string a, string b)
        {
            return a.Replace("\r\n", "\n").Replace('\r', '\n').TrimEnd('\n') == b.Replace("\r\n", "\n").Replace('\r', '\n').TrimEnd('\n');
        }
        // kind: none / all / outline / thick / top / bottom / left / right
        internal List<FChange> BorderChanges(int r1, int c1, int r2, int c2, string kind)
        {
            Dictionary<long, CellFmt> work = new Dictionary<long, CellFmt>();
            bool thick = kind == "thick";
            if (kind == "none" || kind == "all")
            {
                bool on = kind == "all";
                for (int r = r1; r <= r2; r++)
                    for (int c = c1; c <= c2; c++)
                    {
                        SetEdge(work, r, c, CellFmt.Bo, on, false);
                        SetEdge(work, r, c, CellFmt.R, on, false);
                        if (r == r1) SetEdge(work, r, c, CellFmt.T, on, false);
                        if (c == c1) SetEdge(work, r, c, CellFmt.L, on, false);
                    }
            }
            else
            {
                bool o = kind == "outline" || thick;
                for (int c = c1; c <= c2; c++)
                {
                    if (o || kind == "top") SetEdge(work, r1, c, CellFmt.T, true, thick);
                    if (o || kind == "bottom") SetEdge(work, r2, c, CellFmt.Bo, true, thick);
                }
                for (int r = r1; r <= r2; r++)
                {
                    if (o || kind == "left") SetEdge(work, r, c1, CellFmt.L, true, thick);
                    if (o || kind == "right") SetEdge(work, r, c2, CellFmt.R, true, thick);
                }
            }
            List<FChange> fch = new List<FChange>();
            foreach (KeyValuePair<long, CellFmt> kv in work)
            {
                FChange x = new FChange(); x.R = Sheet.KeyR(kv.Key); x.C = Sheet.KeyC(kv.Key); x.Old = GetFmt(x.R, x.C); x.New = kv.Value;
                fch.Add(x);
            }
            return fch;
        }
        void Border(string kind)
        {
            if (grid.IsCurrentCellInEditMode) grid.EndEdit();
            int r1, c1, r2, c2;
            if (!SelBounds(out r1, out c1, out r2, out c2)) return;
            if (recording && !macroRunning)
                recLines.Add("Range(\"" + Sheet.ColName(c1) + (r1 + 1) + (r1 == r2 && c1 == c2 ? "" : ":" + Sheet.ColName(c2) + (r2 + 1)) + "\").SetBorder(\"" + kind + "\")");
            Apply(new List<Change>(), BorderChanges(r1, c1, r2, c2, kind));
        }
        Bitmap BorderIcon(string kind)
        {
            int n = Math.Max(16, (int)(16 * scale));
            Bitmap b = new Bitmap(n, n);
            using (Graphics g = Graphics.FromImage(b))
            using (Pen thin = new Pen(Color.FromArgb(190, 190, 190)))
            using (Pen ink = new Pen(dark ? Color.Gainsboro : Color.Black, kind == "thick" ? 2f : 1f))
            {
                g.Clear(Color.Transparent);
                int a = 2, z = n - 3, m = n / 2;
                g.DrawRectangle(thin, a, a, z - a, z - a); g.DrawLine(thin, m, a, m, z); g.DrawLine(thin, a, m, z, m);
                if (kind == "all") { g.DrawRectangle(ink, a, a, z - a, z - a); g.DrawLine(ink, m, a, m, z); g.DrawLine(ink, a, m, z, m); }
                else if (kind == "outline" || kind == "thick") g.DrawRectangle(ink, a, a, z - a, z - a);
                else if (kind == "top") g.DrawLine(ink, a, a, z, a);
                else if (kind == "bottom") g.DrawLine(ink, a, z, z, z);
                else if (kind == "left") g.DrawLine(ink, a, a, a, z);
                else if (kind == "right") g.DrawLine(ink, z, a, z, z);
            }
            return b;
        }
        ToolStripDropDownButton BorderButton()
        {
            ToolStripDropDownButton bb = new ToolStripDropDownButton(L.T("罫線"), BorderIcon("all"));
            bb.Tag = "border:all"; themedIcons.Add(bb); borderBtn = bb;
            bb.ToolTipText = L.T("選択範囲に枠線を引く");
            string[] kinds = { "all", "outline", "thick", "bottom", "top", "left", "right", "none" };
            string[] names = { L.T("格子"), L.T("外枠"), L.T("太い外枠"), L.T("下罫線"), L.T("上罫線"), L.T("左罫線"), L.T("右罫線"), L.T("枠なし") };
            for (int i = 0; i < kinds.Length; i++)
            {
                string kind = kinds[i];
                if (kind == "none") bb.DropDownItems.Add(new ToolStripSeparator());
                ToolStripMenuItem it = new ToolStripMenuItem(names[i], BorderIcon(kind));
                it.Tag = "border:" + kind; themedIcons.Add(it);
                it.Click += delegate { Border(kind); };
                bb.DropDownItems.Add(it);
            }
            return bb;
        }
        // ---- アイコンのツールバー (絵はすべてここで描いています)
        Bitmap ToolIcon(string kind)
        {
            int n = Math.Max(16, (int)(16 * scale));
            Bitmap b = new Bitmap(n, n);
            using (Graphics g = Graphics.FromImage(b))
            using (Pen ink = new Pen(InkColor, 1.2f))
            using (Brush paper = new SolidBrush(Color.White))
            using (Brush blue = new SolidBrush(Color.FromArgb(47, 110, 201)))
            using (Brush gold = new SolidBrush(Color.FromArgb(240, 190, 70)))
            using (Brush green = new SolidBrush(Color.FromArgb(46, 140, 70)))
            {
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);
                g.ScaleTransform(n / 16f, n / 16f);
                ink.LineJoin = System.Drawing.Drawing2D.LineJoin.Round;
                switch (kind)
                {
                    case "new":
                        {
                            PointF[] pg = { new PointF(3.5f, 1.5f), new PointF(9.5f, 1.5f), new PointF(12.5f, 4.5f), new PointF(12.5f, 14.5f), new PointF(3.5f, 14.5f) };
                            g.FillPolygon(paper, pg); g.DrawPolygon(ink, pg);
                            g.DrawLine(ink, 9.5f, 1.5f, 9.5f, 4.5f); g.DrawLine(ink, 9.5f, 4.5f, 12.5f, 4.5f);
                            g.FillEllipse(gold, 1f, 1f, 5f, 5f);
                            break;
                        }
                    case "open":
                        {
                            PointF[] back = { new PointF(1.5f, 3.5f), new PointF(6f, 3.5f), new PointF(7.5f, 5f), new PointF(13.5f, 5f), new PointF(13.5f, 13f), new PointF(1.5f, 13f) };
                            g.FillPolygon(gold, back); g.DrawPolygon(ink, back);
                            PointF[] front = { new PointF(3.5f, 7.5f), new PointF(15f, 7.5f), new PointF(13.5f, 13f), new PointF(1.5f, 13f) };
                            using (Brush lite = new SolidBrush(Color.FromArgb(252, 221, 130))) g.FillPolygon(lite, front);
                            g.DrawPolygon(ink, front);
                            break;
                        }
                    case "save":
                        {
                            PointF[] body = { new PointF(2f, 2f), new PointF(12f, 2f), new PointF(14f, 4f), new PointF(14f, 14f), new PointF(2f, 14f) };
                            g.FillPolygon(blue, body);
                            g.FillRectangle(paper, 4.5f, 2f, 6.5f, 4.2f);
                            g.FillRectangle(blue, 8.6f, 2.7f, 1.5f, 2.8f);
                            g.FillRectangle(paper, 4f, 8.5f, 8f, 5.5f);
                            break;
                        }
                    case "undo":
                    case "redo":
                        if (kind == "redo") { g.TranslateTransform(16f, 0f); g.ScaleTransform(-1f, 1f); }   // 進むは戻るの左右反転
                        using (Pen pn = new Pen(InkColor, 2f))
                        {
                            g.DrawArc(pn, 4f, 4.5f, 9f, 8f, 200f, 220f);
                            PointF[] head = { new PointF(1.2f, 7.8f), new PointF(6.6f, 8.6f), new PointF(3.4f, 3.2f) };
                            using (Brush dk = new SolidBrush(InkColor)) g.FillPolygon(dk, head);
                        }
                        break;
                    case "copy":
                        g.FillRectangle(paper, 2.5f, 1.5f, 7f, 9f); g.DrawRectangle(ink, 2.5f, 1.5f, 7f, 9f);
                        g.FillRectangle(paper, 6.5f, 5.5f, 7f, 9f); g.DrawRectangle(ink, 6.5f, 5.5f, 7f, 9f);
                        g.DrawLine(Pens.Gray, 8f, 8.5f, 12f, 8.5f); g.DrawLine(Pens.Gray, 8f, 11f, 12f, 11f);
                        break;
                    case "cut":
                        g.DrawLine(ink, 4.5f, 1.5f, 10.5f, 10f); g.DrawLine(ink, 11.5f, 1.5f, 5.5f, 10f);
                        g.DrawEllipse(ink, 2f, 9.5f, 4.2f, 4.2f); g.DrawEllipse(ink, 9.8f, 9.5f, 4.2f, 4.2f);
                        break;
                    case "paste":
                        using (Brush board = new SolidBrush(Color.FromArgb(176, 132, 84)))
                        {
                            g.FillRectangle(board, 2f, 2.5f, 10.5f, 12f); g.DrawRectangle(ink, 2f, 2.5f, 10.5f, 12f);
                            g.FillRectangle(Brushes.Gray, 5f, 1f, 4.5f, 3f);
                            g.FillRectangle(paper, 6.5f, 6.5f, 8f, 8.5f); g.DrawRectangle(ink, 6.5f, 6.5f, 8f, 8.5f);
                            g.DrawLine(Pens.Gray, 8f, 9.5f, 13f, 9.5f); g.DrawLine(Pens.Gray, 8f, 12f, 13f, 12f);
                        }
                        break;
                    case "find":
                    case "findnext":
                    case "findprev":
                        using (Pen lens = new Pen(InkColor, 1.6f))
                        using (Pen grip = new Pen(InkColor, 2.4f))
                        using (Brush glass = new SolidBrush(Color.FromArgb(205, 230, 250)))
                        {
                            bool arrow = kind != "find";
                            float d = arrow ? 7.5f : 9f;
                            g.FillEllipse(glass, 1.5f, 1.5f, d, d); g.DrawEllipse(lens, 1.5f, 1.5f, d, d);
                            g.DrawLine(grip, 1.5f + d * 0.86f, 1.5f + d * 0.86f, arrow ? 10.5f : 14f, arrow ? 10.5f : 14f);
                            if (arrow)
                            {
                                bool down = kind == "findnext";
                                g.FillRectangle(green, 11.2f, down ? 3.5f : 8f, 2.6f, 5f);
                                PointF[] tip = down
                                    ? new PointF[] { new PointF(9f, 8.5f), new PointF(16f, 8.5f), new PointF(12.5f, 14.5f) }
                                    : new PointF[] { new PointF(9f, 8f), new PointF(16f, 8f), new PointF(12.5f, 2f) };
                                g.FillPolygon(green, tip);
                            }
                        }
                        break;
                    case "jump":
                        g.FillRectangle(paper, 1.5f, 3.5f, 13f, 9f); g.DrawRectangle(ink, 1.5f, 3.5f, 13f, 9f);
                        g.FillRectangle(blue, 3.5f, 7.2f, 5f, 1.8f);
                        g.FillPolygon(blue, new PointF[] { new PointF(8f, 5f), new PointF(12.5f, 8.1f), new PointF(8f, 11.2f) });
                        break;
                    case "freeze":
                        g.FillRectangle(paper, 1.5f, 2.5f, 13f, 11f);
                        g.FillRectangle(blue, 1.5f, 2.5f, 13f, 3.2f);
                        g.FillRectangle(blue, 1.5f, 8.2f, 13f, 1.6f);
                        g.DrawRectangle(ink, 1.5f, 2.5f, 13f, 11f);
                        break;
                    case "grid":
                        using (Pen gp = new Pen(InkColor, 1f))
                        {
                            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.None;
                            gp.DashStyle = System.Drawing.Drawing2D.DashStyle.Dot;
                            for (int q = 0; q < 4; q++) { float v = 2f + q * 4f; g.DrawLine(gp, v, 2f, v, 14f); g.DrawLine(gp, 2f, v, 14f, v); }
                            using (Pen slash = new Pen(Color.FromArgb(220, 60, 60), 1.8f))
                            {
                                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                                g.DrawLine(slash, 1.5f, 14.5f, 14.5f, 1.5f);
                            }
                        }
                        break;
                    case "dark":
                        using (System.Drawing.Drawing2D.GraphicsPath moon = new System.Drawing.Drawing2D.GraphicsPath())
                        using (System.Drawing.Drawing2D.GraphicsPath bite = new System.Drawing.Drawing2D.GraphicsPath())
                        {
                            moon.AddEllipse(1.5f, 1.5f, 13f, 13f); bite.AddEllipse(6f, 0f, 11.5f, 11.5f);
                            using (Region rg = new Region(moon)) { rg.Exclude(bite); g.FillRegion(gold, rg); }
                            g.FillEllipse(gold, 11f, 3f, 1.6f, 1.6f); g.FillEllipse(gold, 13f, 7f, 1.2f, 1.2f);
                        }
                        break;
                    case "help":
                        g.FillEllipse(blue, 1.5f, 1.5f, 13f, 13f);
                        using (Font f = new Font("Arial", 10f, FontStyle.Bold, GraphicsUnit.Pixel))
                        using (StringFormat sf = new StringFormat())
                        {
                            sf.Alignment = StringAlignment.Center; sf.LineAlignment = StringAlignment.Center;
                            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAlias;
                            g.DrawString("?", f, Brushes.White, new RectangleF(1.5f, 2f, 13f, 13f), sf);
                        }
                        break;
                }
            }
            return b;
        }
        ToolStripButton IconButton(ToolStrip ts, string kind, string tip, EventHandler h)
        {
            ToolStripButton b = new ToolStripButton(ToolIcon(kind));
            b.DisplayStyle = ToolStripItemDisplayStyle.Image;
            b.ToolTipText = tip; b.Click += h;
            b.Margin = new Padding(1, 1, 1, 2);
            b.Tag = kind; themedIcons.Add(b);
            ts.Items.Add(b);
            return b;
        }
        ToolStrip BuildIconBar()
        {
            ToolStrip ts = new ToolStrip();
            ts.GripStyle = ToolStripGripStyle.Hidden;
            ts.ImageScalingSize = new Size(Math.Max(16, (int)(16 * scale)), Math.Max(16, (int)(16 * scale)));
            ts.Padding = new Padding(4, 1, 4, 1);
            IconButton(ts, "new", L.T("新規作成 (Ctrl+N)"), delegate { if (ConfirmDiscard()) NewDoc(); });
            IconButton(ts, "open", L.T("開く (Ctrl+O)"), delegate { OpenDialog(); });
            IconButton(ts, "save", L.T("上書き保存 (Ctrl+S)"), delegate { Save(false); });
            ts.Items.Add(new ToolStripSeparator());
            undoBtn = IconButton(ts, "undo", L.T("戻る (元に戻す) (Ctrl+Z)"), delegate { DoUndo(); });
            redoBtn = IconButton(ts, "redo", L.T("進む (やり直し) (Ctrl+Y)"), delegate { DoRedo(); });
            undoBtn.Enabled = false; redoBtn.Enabled = false;
            IconButton(ts, "copy", L.T("コピー (Ctrl+C)"), delegate { Copy(false); });
            IconButton(ts, "cut", L.T("切り取り (Ctrl+X)"), delegate { Copy(true); });
            IconButton(ts, "paste", L.T("貼り付け (Ctrl+V)"), delegate { Paste(); });
            ts.Items.Add(new ToolStripSeparator());
            IconButton(ts, "find", L.T("検索と置換 (Ctrl+F)"), delegate { ShowFind(); });
            IconButton(ts, "findnext", L.T("次を検索 (F3)"), delegate { FindAgain(true); });
            IconButton(ts, "findprev", L.T("前を検索 (Shift+F3)"), delegate { FindAgain(false); });
            ts.Items.Add(new ToolStripSeparator());
            IconButton(ts, "jump", L.T("セル番地を指定して移動 (F5)"), delegate { nameBox.Focus(); nameBox.SelectAll(); });
            freezeBtn = IconButton(ts, "freeze", L.T("先頭行を固定 / 解除"), delegate { miFreeze.Checked = !miFreeze.Checked; ApplyFreeze(); });
            IconButton(ts, "help", L.T("使い方"), delegate { ShowHelp(); });
            ts.Items.Add(new ToolStripSeparator());
            darkBtn = IconButton(ts, "dark", L.T("ダークモード (黒い画面) の切り替え"), delegate { ToggleDark(true); });
            gridBtn = IconButton(ts, "grid", L.T("枠線の表示 / 非表示 (押し込まれている間は非表示)"), delegate { ToggleGrid(true); });
            ToolStripSeparator dbSep = new ToolStripSeparator();
            ToolStripLabel dbLbl = new ToolStripLabel(L.T("テーブル:"));
            dbCombo = new ToolStripComboBox();
            dbCombo.DropDownStyle = ComboBoxStyle.DropDownList; dbCombo.AutoSize = false; dbCombo.Width = (int)(170 * scale);
            dbCombo.ToolTipText = L.T("編集するテーブルを選ぶ");
            dbCombo.SelectedIndexChanged += delegate { if (!dbSyncing && dbCombo.SelectedItem != null) SwitchTable(dbCombo.SelectedItem.ToString()); };
            ToolStripButton dbSave = new ToolStripButton(L.T("DB に保存"));
            dbSave.ToolTipText = L.T("変更をデータベースに書き込む (Ctrl+S)");
            dbSave.Click += delegate { Save(false); };
            ToolStripButton dbPick = new ToolStripButton(L.T("表を選ぶ..."));
            dbPick.ToolTipText = L.T("表の一覧 (行数・列・先頭の行) から選んで開く");
            dbPick.Click += delegate
            {
                if (dbPath == null) return;
                bool cancelled;
                string t = PickTable(dbPath, dbTable, out cancelled);
                if (!cancelled && t != null && t != dbTable) SwitchTable(t);
            };
            dbItems = new ToolStripItem[] { dbSep, dbLbl, dbCombo, dbPick, dbSave };
            foreach (ToolStripItem it in dbItems) { it.Visible = false; ts.Items.Add(it); }
            return ts;
        }
        // ---- オートフィル: 選択範囲の右下の ■ (フィルハンドル) をドラッグすると、連続データを入れる
        bool fillDragging, overHandle; int fR1, fC1, fR2, fC2, fTR, fTC;
        System.Windows.Forms.Timer fillTimer;
        static readonly Color HandleColor = Color.FromArgb(33, 115, 70);
        internal Rectangle HandleRect()
        {
            if (grid.CurrentCell == null || grid.IsCurrentCellInEditMode) return Rectangle.Empty;
            int r1, c1, r2, c2;
            if (!SelBounds(out r1, out c1, out r2, out c2) || r2 >= grid.RowCount || c2 >= grid.ColumnCount) return Rectangle.Empty;
            Rectangle rc = grid.GetCellDisplayRectangle(c2, r2, false);
            if (rc.Width <= 0 || rc.Height <= 0) return Rectangle.Empty;
            int n = Math.Max(6, (int)(6 * scale));
            return new Rectangle(rc.Right - n / 2 - 1, rc.Bottom - n / 2 - 1, n, n);
        }
        int EdgeY(int r, bool bottom)
        {
            Rectangle x = grid.GetRowDisplayRectangle(r, false);
            if (x.Height > 0) return bottom ? x.Bottom : x.Top;
            return r < Math.Max(0, grid.FirstDisplayedScrollingRowIndex) ? grid.ColumnHeadersHeight : grid.ClientSize.Height;
        }
        int EdgeX(int c, bool right)
        {
            Rectangle x = grid.GetColumnDisplayRectangle(c, false);
            if (x.Width > 0) return right ? x.Right : x.Left;
            return c < Math.Max(0, grid.FirstDisplayedScrollingColumnIndex) ? grid.RowHeadersWidth : grid.ClientSize.Width;
        }
        // 目標のセルから伸ばす向きと範囲を決める。縦と横では、はみ出しの大きいほうへ伸ばす
        static bool FillPlan(int r1, int c1, int r2, int c2, int tr, int tc, out bool vertical, out int from, out int to)
        {
            int dr = tr > r2 ? tr - r2 : tr < r1 ? tr - r1 : 0;
            int dc = tc > c2 ? tc - c2 : tc < c1 ? tc - c1 : 0;
            vertical = Math.Abs(dr) >= Math.Abs(dc);
            from = to = 0;
            if (dr == 0 && dc == 0) return false;
            if (vertical) { if (dr > 0) { from = r2 + 1; to = r2 + dr; } else { from = r1 + dr; to = r1 - 1; } }
            else { if (dc > 0) { from = c2 + 1; to = c2 + dc; } else { from = c1 + dc; to = c1 - 1; } }
            return true;
        }
        void Fill_Paint(object s, PaintEventArgs e)
        {
            if (fillDragging)
            {
                bool v; int from, to;
                int a1 = fR1, b1 = fC1, a2 = fR2, b2 = fC2;
                if (FillPlan(fR1, fC1, fR2, fC2, fTR, fTC, out v, out from, out to))
                {
                    if (v) { a1 = Math.Min(a1, from); a2 = Math.Max(a2, to); } else { b1 = Math.Min(b1, from); b2 = Math.Max(b2, to); }
                }
                Rectangle pr = Rectangle.FromLTRB(EdgeX(b1, false), EdgeY(a1, false), EdgeX(b2, true), EdgeY(a2, true));
                using (Pen pn = new Pen(dark ? Color.Gainsboro : Color.FromArgb(70, 70, 70), 2f))
                {
                    pn.DashStyle = System.Drawing.Drawing2D.DashStyle.Dash;
                    e.Graphics.DrawRectangle(pn, pr.X + 1, pr.Y + 1, Math.Max(1, pr.Width - 3), Math.Max(1, pr.Height - 3));
                }
            }
            Rectangle h = HandleRect();
            if (h.IsEmpty) return;
            e.Graphics.FillRectangle(dark ? Brushes.Black : Brushes.White, Rectangle.Inflate(h, 1, 1));
            using (Brush b = new SolidBrush(HandleColor)) e.Graphics.FillRectangle(b, h);
        }
        bool Fill_MouseDown(MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Left || fillDragging) return false;
            Rectangle h = HandleRect();
            if (h.IsEmpty || !Rectangle.Inflate(h, 3, 3).Contains(e.Location)) return false;
            if (!SelBounds(out fR1, out fC1, out fR2, out fC2)) return false;
            fTR = fR2; fTC = fC2; fillDragging = true;
            grid.Capture = true;
            if (fillTimer == null)
            {
                fillTimer = new System.Windows.Forms.Timer(); fillTimer.Interval = 60;
                fillTimer.Tick += delegate { FillAutoScroll(); };
            }
            fillTimer.Start();
            Msg(L.T("ドラッグした先まで連続データを入れます (Esc で取り消し、Ctrl を押しながら離すとコピー / 連番を切り替え)"));
            return true;
        }
        bool Fill_MouseMove(MouseEventArgs e)
        {
            if (fillDragging) { FillTrack(e.Location); return true; }
            Rectangle h = HandleRect();
            bool over = e.Button == MouseButtons.None && !h.IsEmpty && Rectangle.Inflate(h, 3, 3).Contains(e.Location);
            if (over != overHandle) { overHandle = over; grid.Cursor = over ? Cursors.Cross : Cursors.Default; }
            return over;
        }
        bool Fill_MouseUp(MouseEventArgs e)
        {
            if (!fillDragging) return false;
            FillTrack(e.Location);
            EndFillDrag();
            AutoFill(fR1, fC1, fR2, fC2, fTR, fTC, (ModifierKeys & Keys.Control) != 0);
            return true;
        }
        bool Fill_DoubleClick(MouseEventArgs e)
        {
            Rectangle h = HandleRect();
            if (e.Button != MouseButtons.Left || h.IsEmpty || !Rectangle.Inflate(h, 3, 3).Contains(e.Location)) return false;
            FillToNeighborEnd();
            return true;
        }
        void EndFillDrag()
        {
            fillDragging = false; grid.Capture = false;
            if (fillTimer != null) fillTimer.Stop();
            grid.Invalidate();
        }
        void FillTrack(Point p)
        {
            int right = grid.ClientSize.Width - SystemInformation.VerticalScrollBarWidth - 2, bottom = grid.ClientSize.Height - SystemInformation.HorizontalScrollBarHeight - 2;
            int x = Math.Max(grid.RowHeadersWidth + 1, Math.Min(right, p.X)), y = Math.Max(grid.ColumnHeadersHeight + 1, Math.Min(bottom, p.Y));
            DataGridView.HitTestInfo hit = grid.HitTest(x, y);
            if (hit.RowIndex >= 0) fTR = hit.RowIndex;
            if (hit.ColumnIndex >= 0) fTC = hit.ColumnIndex;
            bool v; int from, to;
            if (FillPlan(fR1, fC1, fR2, fC2, fTR, fTC, out v, out from, out to))
                Msg(L.T("離すと ") + (v ? Sheet.ColName(fC1) + (from + 1) + ":" + Sheet.ColName(fC2) + (to + 1) : Sheet.ColName(from) + (fR1 + 1) + ":" + Sheet.ColName(to) + (fR2 + 1)) + L.T(" に入ります"));
            grid.Invalidate();
        }
        // 端までドラッグしたら自動でスクロールする
        void FillAutoScroll()
        {
            if (!fillDragging) { fillTimer.Stop(); return; }
            Point p = grid.PointToClient(Cursor.Position);
            int right = grid.ClientSize.Width - SystemInformation.VerticalScrollBarWidth, bottom = grid.ClientSize.Height - SystemInformation.HorizontalScrollBarHeight;
            try
            {
                int fr = grid.FirstDisplayedScrollingRowIndex, fc = grid.FirstDisplayedScrollingColumnIndex;
                if (p.Y > bottom - 4 && fr >= 0) { EnsureRows(fr + grid.DisplayedRowCount(false) + 2); if (fr + 1 < grid.RowCount) grid.FirstDisplayedScrollingRowIndex = fr + 1; }
                else if (p.Y < grid.ColumnHeadersHeight && fr > 0) grid.FirstDisplayedScrollingRowIndex = fr - 1;
                if (p.X > right - 4 && fc >= 0 && fc + 1 < grid.ColumnCount) grid.FirstDisplayedScrollingColumnIndex = fc + 1;
                else if (p.X < grid.RowHeadersWidth && fc > 0) grid.FirstDisplayedScrollingColumnIndex = fc - 1;
            }
            catch (Exception) { }
            FillTrack(p);
        }
        // ■ のダブルクリック: 隣の列のデータが続くところまで下へ伸ばす
        internal void FillToNeighborEnd()
        {
            int r1, c1, r2, c2;
            if (!SelBounds(out r1, out c1, out r2, out c2)) return;
            int col = -1;
            if (c1 > 0 && sheet.Raw(r2, c1 - 1) != null) col = c1 - 1;
            else if (c2 + 1 < cols && sheet.Raw(r2, c2 + 1) != null) col = c2 + 1;
            if (col < 0) { Msg(L.T("隣の列にデータがないため、ダブルクリックでは伸ばせません。■ を下へドラッグしてください")); return; }
            int end = r2;
            while (end + 1 < rows && sheet.Raw(end + 1, col) != null) end++;
            if (end == r2) { Msg(L.T("隣の列のデータがこの行で終わっているため、伸ばす先がありません")); return; }
            AutoFill(r1, c1, r2, c2, end, c2, false);
        }
        internal void AutoFill(int r1, int c1, int r2, int c2, int tr, int tc, bool ctrl)
        {
            bool vertical; int from, to;
            if (!FillPlan(r1, c1, r2, c2, tr, tc, out vertical, out from, out to)) { grid.Invalidate(); return; }
            from = Math.Max(0, from); to = Math.Min((vertical ? rows : cols) - 1, to);
            if (from > to) return;
            if (vertical) EnsureRows(Math.Max(r2, to));
            int n = vertical ? r2 - r1 + 1 : c2 - c1 + 1, start = vertical ? r1 : c1;
            int l0 = vertical ? c1 : r1, l1 = vertical ? c2 : r2;
            List<Change> ch = new List<Change>();
            Dictionary<long, CellFmt> work = new Dictionary<long, CellFmt>();
            List<int[]> edges = new List<int[]>();
            for (int line = l0; line <= l1; line++)
            {
                string[] src = new string[n]; CellFmt[] sf = new CellFmt[n]; int[] sb = new int[n];
                for (int i = 0; i < n; i++)
                {
                    int r = vertical ? r1 + i : line, c = vertical ? line : c1 + i;
                    src[i] = sheet.Raw(r, c); sf[i] = GetFmt(r, c); sb[i] = EffectiveBorder(r, c);
                }
                FillSeries fs = new FillSeries(src, ctrl);
                for (int t = from; t <= to; t++)
                {
                    int k = t - start, m = ((k % n) + n) % n;
                    int r = vertical ? t : line, c = vertical ? line : t;
                    AddChange(ch, r, c, fs.Value(k, vertical));
                    CellFmt nf = sf[m] == null ? new CellFmt() : sf[m].Clone();
                    nf.Bd = 0;
                    work[Sheet.Key(r, c)] = nf;
                    if (sb[m] != 0) edges.Add(new int[] { r, c, sb[m] });
                }
            }
            // 罫線は引くだけにして、元の範囲と接する線を消さないようにする
            foreach (int[] e in edges)
                foreach (int side in new int[] { CellFmt.T, CellFmt.Bo, CellFmt.L, CellFmt.R })
                    if ((e[2] & side) != 0) SetEdge(work, e[0], e[1], side, true, (e[2] & (side << 4)) != 0);
            Apply(ch, WorkToChanges(work));
            int a1 = vertical ? Math.Min(r1, from) : r1, a2 = vertical ? Math.Max(r2, to) : r2;
            int b1 = vertical ? c1 : Math.Min(c1, from), b2 = vertical ? c2 : Math.Max(c2, to);
            grid.ClearSelection();
            grid.CurrentCell = Cell(c1, r1);
            SelectRect(a1, b1, a2, b2);
            Msg((to - from + 1) + (vertical ? L.T(" 行") : L.T(" 列")) + L.T("に連続データを入れました (") + Sheet.ColName(b1) + (a1 + 1) + ":" + Sheet.ColName(b2) + (a2 + 1) + ")");
        }

        // ---- 枠線の表示 / 非表示 (自分で引いた罫線は消えません)
        void ToggleGrid(bool save)
        {
            grid.EndEdit();
            showGrid = !showGrid;
            grid.CellBorderStyle = showGrid ? DataGridViewCellBorderStyle.Single : DataGridViewCellBorderStyle.None;
            if (gridBtn != null) gridBtn.Checked = !showGrid;
            if (miGrid != null) miGrid.Checked = showGrid;
            grid.Invalidate();
            if (save) SaveSettings();
            Msg(showGrid ? L.T("枠線を表示しました") : L.T("枠線を非表示にしました (罫線はそのまま表示されます)"));
        }
        // ---- ダークモード
        void ToggleDark(bool save)
        {
            grid.EndEdit();
            dark = !dark;
            ApplyTheme();
            BuildGrid();
            AutoFitCode();
            if (save) SaveSettings();
            Msg(dark ? L.T("ダークモードにしました") : L.T("通常の表示に戻しました"));
        }
        void ApplyTheme()
        {
            Color back = dark ? Color.FromArgb(12, 12, 12) : Color.White;
            Color fore = dark ? Color.FromArgb(204, 204, 204) : Color.Black;
            Color head = dark ? Color.FromArgb(28, 28, 28) : Color.FromArgb(242, 242, 242);
            Color headFore = dark ? Color.FromArgb(150, 150, 150) : SystemColors.ControlText;
            Color chrome = dark ? Color.FromArgb(24, 24, 24) : SystemColors.Control;
            cFore = fore;
            grid.DefaultCellStyle.BackColor = back; grid.DefaultCellStyle.ForeColor = fore;
            grid.DefaultCellStyle.SelectionBackColor = dark ? Color.FromArgb(38, 79, 120) : Color.FromArgb(204, 226, 250);
            grid.DefaultCellStyle.SelectionForeColor = dark ? Color.White : Color.Black;
            grid.BackgroundColor = dark ? Color.Black : Color.FromArgb(236, 236, 236);
            grid.GridColor = dark ? Color.FromArgb(48, 48, 48) : Color.FromArgb(214, 214, 214);
            grid.CellBorderStyle = showGrid ? DataGridViewCellBorderStyle.Single : DataGridViewCellBorderStyle.None;
            foreach (DataGridViewCellStyle hs in new DataGridViewCellStyle[] { grid.ColumnHeadersDefaultCellStyle, grid.RowHeadersDefaultCellStyle })
            {
                hs.BackColor = head; hs.ForeColor = headFore; hs.SelectionBackColor = dark ? Color.FromArgb(45, 45, 48) : head; hs.SelectionForeColor = dark ? Color.White : headFore;
            }
            grid.TopLeftHeaderCell.Style.BackColor = head;
            grid.ColumnHeadersBorderStyle = dark ? DataGridViewHeaderBorderStyle.Single : DataGridViewHeaderBorderStyle.Raised;
            grid.RowHeadersBorderStyle = dark ? DataGridViewHeaderBorderStyle.Single : DataGridViewHeaderBorderStyle.Raised;
            BackColor = chrome;
            if (barPanel != null) barPanel.BackColor = chrome;
            if (fxLabel != null) fxLabel.ForeColor = dark ? Color.FromArgb(120, 200, 120) : Color.Gray;
            foreach (TextBox tb in new TextBox[] { nameBox, fxBox })
            {
                tb.BackColor = dark ? Color.FromArgb(12, 12, 12) : SystemColors.Window; tb.ForeColor = fore;
                tb.BorderStyle = dark ? BorderStyle.FixedSingle : BorderStyle.Fixed3D;
            }
            ToolStripManager.Renderer = dark ? (ToolStripRenderer)new ThemeRenderer(new DarkColors(), Color.FromArgb(222, 222, 222)) : new ToolStripProfessionalRenderer();
            foreach (ToolStripComboBox cb in new ToolStripComboBox[] { fontBox, sizeBox, dbCombo })
            {
                if (cb == null) continue;
                cb.ComboBox.BackColor = dark ? Color.FromArgb(40, 40, 40) : SystemColors.Window; cb.ComboBox.ForeColor = fore;
                cb.FlatStyle = dark ? FlatStyle.Flat : FlatStyle.Popup;
            }
            foreach (ToolStripItem it in themedIcons)
            {
                string k = it.Tag as string;
                if (k == null) continue;
                it.Image = k.StartsWith("border:", StringComparison.Ordinal) ? BorderIcon(k.Substring(7)) : ToolIcon(k);
            }
            if (fgBtn != null) fgBtn.Image = Swatch(lastFg, true);
            if (miDark != null) miDark.Checked = dark;
            if (darkBtn != null) darkBtn.Checked = dark;
            if (gridBtn != null) gridBtn.Checked = !showGrid;
            if (miGrid != null) miGrid.Checked = showGrid;
            try { if (IsHandleCreated) { int on = dark ? 1 : 0; DwmSetWindowAttribute(Handle, 20, ref on, 4); } } catch (Exception) { }
            grid.Invalidate();
            Invalidate(true);
        }
        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            try { if (dark) { int on = 1; DwmSetWindowAttribute(Handle, 20, ref on, 4); } } catch (Exception) { }   // タイトルバーも黒くする (対応している Windows のみ)
        }

        // ---- フォントと文字サイズ
        Font CellFont(CellFmt cf, int st)
        {
            string key = (cf.Fn ?? "") + "|" + cf.Sz.ToString(CultureInfo.InvariantCulture) + "|" + st;
            Font f;
            if (!cellFonts.TryGetValue(key, out f))
            {
                float size = cf.Sz > 0 ? cf.Sz * zoom / 100f : fontSize;
                try { f = new Font(cf.Fn ?? BaseFont, size, (FontStyle)st); }
                catch (Exception) { f = new Font(DefFont, size, (FontStyle)st & FontStyle.Underline); }   // 太字や斜体を持たないフォント
                cellFonts[key] = f;
            }
            return f;
        }
        // 大きな文字のある行は、文字が切れないように行を高くする
        void RebuildRowHeights(bool force)
        {
            bool had = rowTall.Count > 0;
            rowTall.Clear();
            foreach (KeyValuePair<long, CellFmt> kv in fmts)
            {
                if (kv.Value.Sz <= DefSize) continue;
                int r = Sheet.KeyR(kv.Key);
                int need = (int)Math.Ceiling(kv.Value.Sz * zoom / 100f * 96f * scale / 72f * 1.5f) + (int)(5 * scale);
                int cur;
                if (!rowTall.TryGetValue(r, out cur) || need > cur) rowTall[r] = need;
            }
            if (force || had || rowTall.Count > 0) grid.UpdateRowHeightInfo(0, true);
        }
        void ApplySizeText(string t)
        {
            float v;
            if (!float.TryParse((t ?? "").Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out v) || v < 1 || v > 400)
            { Msg(L.T("文字サイズは 1 ～ 400 の数値で指定してください")); grid.Focus(); SyncBar(); return; }
            FormatFont(null, v);
        }
        // name: null なら変更しない / size: 0 なら変更しない
        void FormatFont(string name, float size)
        {
            if (grid.IsCurrentCellInEditMode) grid.EndEdit();
            int r1, c1, r2, c2;
            if (!SelBounds(out r1, out c1, out r2, out c2)) return;
            if (name != null && name.Length == 0) name = null;
            if (name == null && size <= 0) { grid.Focus(); return; }
            if (recording && !macroRunning)
            {
                string a = "Range(\"" + Sheet.ColName(c1) + (r1 + 1) + (r1 == r2 && c1 == c2 ? "" : ":" + Sheet.ColName(c2) + (r2 + 1)) + "\")";
                if (name != null) recLines.Add(a + ".Font.Name = " + VbStr(name));
                if (size > 0) recLines.Add(a + ".Font.Size = " + size.ToString(CultureInfo.InvariantCulture));
            }
            List<FChange> fch = new List<FChange>();
            for (int r = r1; r <= r2; r++)
                for (int c = c1; c <= c2; c++)
                {
                    CellFmt o = GetFmt(r, c), n = o == null ? new CellFmt() : o.Clone();
                    if (name != null) n.Fn = name == DefFont ? null : name;
                    if (size > 0) n.Sz = size == DefSize ? 0 : size;
                    FChange x = new FChange(); x.R = r; x.C = c; x.Old = o; x.New = n;
                    fch.Add(x);
                }
            Apply(new List<Change>(), fch);
            grid.Focus();
        }
        // ---- 文字数カウント
        static int CountChars(string t)
        {
            int n = 0;
            foreach (char ch in t) if (!char.IsLowSurrogate(ch) && ch != '\r' && ch != '\n') n++;
            return n;
        }
        void CountRange(int r1, int c1, int r2, int c2, out long chars, out long noSpace, out int cells, out int lines)
        {
            chars = 0; noSpace = 0; cells = 0;
            HashSet<int> rowsUsed = new HashSet<int>();
            foreach (long k in new List<long>(sheet.Cells.Keys))
            {
                int r = Sheet.KeyR(k), c = Sheet.KeyC(k);
                if (r < r1 || r > r2 || c < c1 || c > c2) continue;
                string t = sheet.Display(r, c);
                if (t.Length == 0) continue;
                cells++; rowsUsed.Add(r);
                foreach (char ch in t)
                {
                    if (char.IsLowSurrogate(ch) || ch == '\r' || ch == '\n') continue;
                    chars++;
                    if (!char.IsWhiteSpace(ch)) noSpace++;
                }
            }
            lines = rowsUsed.Count;
        }
        void ShowCount()
        {
            grid.EndEdit();
            int r1, c1, r2, c2;
            if (!SelBounds(out r1, out c1, out r2, out c2)) return;
            long ch, ns; int ce, li;
            CountRange(r1, c1, r2, c2, out ch, out ns, out ce, out li);
            long ch2, ns2; int ce2, li2;
            CountRange(0, 0, int.MaxValue, int.MaxValue, out ch2, out ns2, out ce2, out li2);
            string sel = Sheet.ColName(c1) + (r1 + 1) + (r1 == r2 && c1 == c2 ? "" : ":" + Sheet.ColName(c2) + (r2 + 1));
            MessageBox.Show(this,
                L.T("【選択範囲 ") + sel + L.T("】\n") +
                L.T("  文字数\t\t\t") + ch.ToString("N0") + "\n" +
                L.T("  文字数 (空白を除く)\t") + ns.ToString("N0") + "\n" +
                L.T("  入力のあるセル\t\t") + ce.ToString("N0") + "\n" +
                L.T("  入力のある行\t\t") + li.ToString("N0") + "\n\n" +
                L.T("【シート全体】\n") +
                L.T("  文字数\t\t\t") + ch2.ToString("N0") + "\n" +
                L.T("  文字数 (空白を除く)\t") + ns2.ToString("N0") + "\n" +
                L.T("  入力のあるセル\t\t") + ce2.ToString("N0") + "\n" +
                L.T("  入力のある行\t\t") + li2.ToString("N0") + "\n\n" +
                L.T("数式のセルは、計算結果として表示されている文字を数えます。"),
                App + L.T(" - 文字数カウント"), MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        // 手で広げたり縮めたりした列幅を、すべて既定の幅に戻す
        void ResetColumnWidths()
        {
            int w = (int)(88 * scale * zoom / 100f);
            foreach (DataGridViewColumn col in grid.Columns) if (col.Width != w) col.Width = w;
        }
        void UpdateUndoButtons()
        {
            if (undoBtn == null) return;
            undoBtn.Enabled = undo.Count > 0; redoBtn.Enabled = redo.Count > 0;
        }
        // ---- ヘルプ
        static readonly string[][] HelpPagesJa = {
            new string[] { "はじめに",
                "■ 基本の操作\r\n" +
                "・セルをクリックして文字や数値を入力し、Enter で確定します。\r\n" +
                "・F2 または ダブルクリックで、入力済みのセルを編集できます。\r\n" +
                "・上の「fx」の欄には、選んでいるセルの中身 (数式) が表示され、そこでも編集できます。\r\n" +
                "・左上の欄にセル番地 (例: B12) を入れて Enter を押すと、そのセルへ移動します。\r\n\r\n" +
                "■ 戻る / 進む\r\n" +
                "・上のツールバーの左向きの矢印 (戻る / Ctrl+Z) で直前の操作を取り消し、右向きの矢印 (進む / Ctrl+Y) で取り消しをやり直します。\r\n" +
                "・マクロ 1 回分の変更は、「戻る」1 回でまとめて元に戻ります。\r\n\r\n" +
                "■ ファイル\r\n" +
                "・CSV / TSV / テキストを開いて保存できます。ウィンドウへのドラッグ&ドロップでも開けます。\r\n" +
                "・Shift_JIS と UTF-8 は自動で判別します。\r\n" +
                "・色や罫線などの書式は、同じ場所の「ファイル名.fmt」に保存されます。ファイルを移動するときは一緒に移してください。\r\n" +
                "・「名前を付けて保存」で「Excel ブック (*.xlsx)」を選ぶと、色・罫線・フォント・数式ごと Excel 形式で保存できます。\r\n" +
                "・.xlsx も開けます (最初のシートだけ。グラフ・図・結合セルなどは読み込みません)。\r\n\r\n" +
                "■ 連続データ (オートフィル)\r\n" +
                "・選んだ範囲の右下の小さな ■ をドラッグすると、Excel と同じように続きを入れます。\r\n" +
                "    1, 2 → 3, 4, 5 …   2026/1/1 → 1/2, 1/3 …   月 → 火, 水 …   item1 → item2 …   No.001 → No.002 …\r\n" +
                "・数値 1 つだけのときはコピーになります。Ctrl を押しながら離すと連番になります。\r\n" +
                "・数式は参照をずらしながらコピーされます。色や罫線も一緒にコピーされます。\r\n" +
                "・■ をダブルクリックすると、隣の列のデータが続くところまで下へ伸ばします。\r\n\r\n" +
                "■ データベース (.db)\r\n" +
                "・SQLite のデータベース (.db / .sqlite / .sqlite3 / .db3) を開くと、テーブルを表として編集できます。\r\n" +
                "・表が 2 つ以上あるときは、開く前に一覧 (行数・列・先頭 5 行) から選べます。あとからは「表を選ぶ...」で選び直せます。\r\n" +
                "・1 行目が列名、A 列が rowid (行の番号) です。この 2 つは直接は編集できません。\r\n" +
                "・セルを直す / 下の空いた行に入力する / 行を削除する、のあと Ctrl+S でデータベースに書き込みます。\r\n" +
                "    書き込む前に件数を確認し、最初の 1 回だけ元のファイルを「ファイル名.bak」にコピーしておきます。\r\n" +
                "・上のツールバーの「テーブル:」で、編集するテーブルを切り替えます。\r\n" +
                "・空のセルは NULL として書き込みます。数式は計算結果を書き込みます。\r\n" +
                "・ビューと rowid のないテーブルは表示のみです。F12 で CSV や Excel に書き出せます。\r\n\r\n" +
                "■ 行と列\r\n" +
                "・右クリック、または「行と列」メニューから、行・列の挿入と削除ができます。\r\n" +
                "・既定は 65,536 行 × 256 列です。「行と列 → 行数の上限と列数の設定」で変更できます。\r\n" +
                "・並べ替えは「データ」メニューから。範囲を選ばないときは、1 行目を見出しとして残りの全行が対象になります。" },
            new string[] { "書式と罫線",
                "範囲を選んでから、ツールバーのボタンを押します。\r\n\r\n" +
                "■ 文字\r\n" +
                "・フォントと文字サイズ … 左端の 2 つの欄で選ぶか、入力して Enter。大きな文字の行は自動で高くなります。\r\n" +
                "・B / I / U … 太字 / 斜体 / 下線 (Ctrl+B / Ctrl+I / Ctrl+U)\r\n" +
                "・文字色 … ボタン本体で直前の色、▼ で色の一覧\r\n\r\n" +
                "■ セル\r\n" +
                "・塗りつぶし … セルの背景色\r\n" +
                "・罫線 … 格子 / 外枠 / 太い外枠 / 下・上・左・右 / 枠なし\r\n" +
                "    「格子」のあと「太い外枠」と重ねると、中は細線・外は太線の表になります。\r\n" +
                "・書式クリア … 色・文字飾り・罫線をまとめて消します。\r\n\r\n" +
                "■ 表示\r\n" +
                "・－ / ＋ で 50～300% に拡大縮小できます (Ctrl+マウスホイールでも可)。\r\n" +
                "・「100%」の表示をクリックすると、倍率を一覧から選べます。\r\n" +
                "\r\n■ 文字数\r\n" +
                "・選んでいる範囲の文字数が、いつも右下に表示されます。\r\n" +
                "・「データ → 文字数カウント」で、空白を除いた文字数やシート全体の文字数も確認できます。\r\n" +
                "・「表示 → 先頭行を固定」で、スクロールしても 1 行目が残ります。\r\n" +
                "\r\n■ 枠線\r\n" +
                "・上のツールバー右端の格子のアイコン、または「表示 → 枠線を表示」で、セルの区切りの薄い線を消せます。\r\n" +
                "・自分で引いた罫線は消えずに残るので、印刷物のような見た目を確認できます。設定は次回起動時も引き継がれます。\r\n" +
                "\r\n■ ダークモード\r\n" +
                "・上のツールバー右端の月のアイコン、または「表示 → ダークモード」で、黒い背景に切り替えられます。\r\n" +
                "・コマンド プロンプトのような、黒地に等幅の文字の表示になります。設定は次回起動時も引き継がれます。\r\n" +
                "・黒い文字を指定したセルは、黒背景では自動で明るい文字色に置き換えて表示します (データは変わりません)。" },
            new string[] { "数式と関数",
                "数式は = で始めます。  例: =SUM(B2:B10)*1.1\r\n\r\n" +
                "■ 演算子\r\n" +
                "  + - * / ^ %    & (文字の連結)    = <> < > <= >=\r\n\r\n" +
                "■ セルの参照\r\n" +
                "  A1 … コピーすると貼り付け先に合わせてずれます (相対参照)\r\n" +
                "  $A$1 … コピーしてもずれません (絶対参照)。数式の編集中に F4 で切り替えられます。\r\n" +
                "  A1:C5 … 範囲\r\n\r\n" +
                "■ 関数\r\n" +
                "  集計    SUM AVERAGE MIN MAX MEDIAN PRODUCT COUNT COUNTA COUNTIF SUMIF\r\n" +
                "  条件    IF AND OR NOT IFERROR\r\n" +
                "  数値    ROUND ROUNDUP ROUNDDOWN INT ABS SQRT POWER MOD PI\r\n" +
                "  文字列  LEN LEFT RIGHT MID UPPER LOWER TRIM CONCAT SUBSTITUTE FIND VALUE\r\n" +
                "  検索    VLOOKUP\r\n" +
                "  日付    TODAY NOW\r\n\r\n" +
                "■ エラーの意味\r\n" +
                "  #DIV/0! … 0 で割った      #VALUE! … 数値でないものを計算した\r\n" +
                "  #NAME?  … 関数名が違う    #REF!   … 参照先のセルが削除された\r\n" +
                "  #N/A    … 見つからない    #CIRC!  … 数式が自分自身を参照している\r\n\r\n" +
                "■ 便利な操作\r\n" +
                "  Alt+=  オート SUM        Ctrl+D / Ctrl+R  下 / 右へコピー\r\n" +
                "  Ctrl+` 数式の表示切り替え   F9  再計算" },
            new string[] { "マクロ",
                "■ 記録して使う\r\n" +
                "1. 「マクロ → マクロの記録 開始/終了」を選ぶ\r\n" +
                "2. セルへの入力や書式設定などを行う\r\n" +
                "3. もう一度同じメニューを選ぶと、Macro1 のような名前で保存されます\r\n" +
                "4. Alt+F8 で一覧から選んで実行します\r\n\r\n" +
                "■ 自分で書く (Alt+F11)\r\n" +
                "Excel の VBA に近い書き方ができます。Sub の中にカーソルを置いて F5 で実行します。\r\n\r\n" +
                "    Sub 例()\r\n" +
                "        For i = 2 To LastRow(1)\r\n" +
                "            If Cells(i, 4).Value >= 500 Then\r\n" +
                "                Cells(i, 4).Font.Bold = True\r\n" +
                "                Cells(i, 4).Interior.Color = RGB(255, 245, 157)\r\n" +
                "            End If\r\n" +
                "        Next\r\n" +
                "        Range(\"A1:E1\").SetBorder(\"thick\")\r\n" +
                "        MsgBox \"完了しました\"\r\n" +
                "    End Sub\r\n\r\n" +
                "■ 使えるもの\r\n" +
                "  Range(\"A1:B3\")  Cells(行, 列)  ActiveCell  Selection\r\n" +
                "  .Value  .Formula  .Text  .Row  .Column  .Offset(行, 列)  .End(xlUp)\r\n" +
                "  .Font.Bold / .Italic / .Underline / .Color    .Interior.Color    RGB(r, g, b)\r\n" +
                "  .SetBorder(\"all\")  … all outline thick top bottom left right none\r\n" +
                "  .ClearContents  .ClearFormats  .Select\r\n" +
                "  Rows.Count  LastRow(列)  InsertRows 行, 数  DeleteRows 行, 数\r\n" +
                "  MsgBox  InputBox  For / If / Do などの構文\r\n\r\n" +
                "■ 注意\r\n" +
                "・Worksheets や Application など、使えない VBA の命令もあります。\r\n" +
                "・終わらないループを書くとアプリが固まります。実行前に保存しておくと安心です。\r\n" +
                "・マクロは exe と同じ場所の YuuriEditor.macros.vb に保存されます。" },
            new string[] { "コード",
                "HTML / Python / C などのコードを入れると、自動で色分けして等幅の文字で表示します。\r\n\r\n" +
                "・コードのファイル (.html .py .c .js など) を開くと、カンマで区切らず 1 行を A 列の 1 セルに入れます。\r\n" +
                "・コードを貼り付けたときも、A 列に 1 行ずつ入ります。\r\n" +
                "・A 列の幅は、いちばん長い行に合わせて自動で変わります。\r\n" +
                "・保存すると、元の形のまま (引用符などを足さずに) 書き出します。\r\n" +
                "・自分で文字色を付けたセルは、その色が優先されます。\r\n" +
                "・「表示 → コードを自動で色分け」でオフにできます。\r\n\r\n" +
                "言語は行ごとに判定し、判定できない行はすぐ上のコード行の言語を引き継ぎます。\r\n" +
                "複数行にまたがるコメントや文字列は、行ごとに別々に判定されます。" },
            new string[] { "ショートカット",
                "■ 移動と選択\r\n" +
                "  Ctrl+矢印              データの端へ移動\r\n" +
                "  Ctrl+Shift+矢印        データの端まで選択\r\n" +
                "  Ctrl+Home / Ctrl+End   先頭 / データの最後のセルへ\r\n" +
                "  Ctrl+Space / Shift+Space  列全体 / 行全体を選択\r\n" +
                "  列見出しをドラッグ      複数の列を選択 (Shift+クリックでも可)\r\n" +
                "  Ctrl+A                 すべて選択\r\n" +
                "  F5 / Ctrl+G            セル番地を指定してジャンプ\r\n" +
                "  Shift+Enter / Shift+Tab  上 / 左へ移動\r\n\r\n" +
                "■ 編集\r\n" +
                "  F2                     セルを編集\r\n" +
                "  BackSpace              内容を消して編集開始\r\n" +
                "  Delete                 クリア\r\n" +
                "  Ctrl+Enter             入力中の内容を選択範囲すべてに入力\r\n" +
                "  Ctrl+Z / Ctrl+Y        戻る / 進む\r\n" +
                "  Ctrl+C / X / V         コピー / 切り取り / 貼り付け\r\n" +
                "  Ctrl+Shift+V           値のみ貼り付け\r\n" +
                "  Ctrl+D / Ctrl+R        下 / 右方向へコピー\r\n" +
                "  Ctrl+; / Ctrl+:        今日の日付 / 現在の時刻\r\n" +
                "  Alt+=                  オート SUM\r\n" +
                "  Ctrl++ / Ctrl+-        行 (列全体を選択中は列) の挿入 / 削除\r\n" +
                "  Ctrl+B / I / U         太字 / 斜体 / 下線\r\n\r\n" +
                "■ その他\r\n" +
                "  Ctrl+F / Ctrl+H        検索と置換\r\n" +
                "  F3 / Shift+F3          次を検索 / 前を検索\r\n" +
                "  Ctrl+N / O / S / F12   新規 / 開く / 保存 / 名前を付けて保存\r\n" +
                "  Ctrl+マウスホイール      拡大 / 縮小\r\n" +
                "  Alt+F8 / Alt+F11       マクロの実行 / 編集\r\n" +
                "  F1                     使える関数" },
        };
        static readonly string[][] HelpPagesEn = {
            new string[] { "Getting started",
                "■ Basics\r\n" +
                "- Click a cell, type text or a number, and press Enter.\r\n" +
                "- Press F2 or double-click to edit a cell that already has content.\r\n" +
                "- The \"fx\" bar at the top shows the content (formula) of the selected cell; you can edit it there too.\r\n" +
                "- Type a cell address (e.g. B12) in the box at the top left and press Enter to jump there.\r\n\r\n" +
                "■ Back / Forward\r\n" +
                "- The left arrow on the top toolbar (Back / Ctrl+Z) undoes the last action; the right arrow (Forward / Ctrl+Y) redoes it.\r\n" +
                "- All changes made by one macro run are undone with a single Back.\r\n\r\n" +
                "■ Files\r\n" +
                "- Open and save CSV / TSV / text files. You can also drag & drop a file onto the window.\r\n" +
                "- Shift_JIS and UTF-8 are detected automatically.\r\n" +
                "- Colors, borders and other formats are saved in \"filename.fmt\" next to the file. Move it together with the file.\r\n" +
                "- Choose \"Excel workbook (*.xlsx)\" in Save As to save with colors, borders, fonts and formulas in Excel format.\r\n" +
                "- .xlsx files can be opened too (first sheet only; charts, pictures and merged cells are not loaded).\r\n\r\n" +
                "■ Fill series (AutoFill)\r\n" +
                "- Drag the small ■ at the bottom right of the selection to continue the data, just like Excel.\r\n" +
                "    1, 2 → 3, 4, 5 …   2026/1/1 → 1/2, 1/3 …   Mon → Tue, Wed …   item1 → item2 …   No.001 → No.002 …\r\n" +
                "- A single number is copied. Hold Ctrl when releasing to make a series.\r\n" +
                "- Formulas are copied with their references shifted. Colors and borders are copied too.\r\n" +
                "- Double-click the ■ to fill down as far as the data in the next column goes.\r\n\r\n" +
                "■ Databases (.db)\r\n" +
                "- Open an SQLite database (.db / .sqlite / .sqlite3 / .db3) to edit its tables as a sheet.\r\n" +
                "- If it has two or more tables, you choose one from a list (row count, columns, first 5 rows) before it opens. Use \"Choose table...\" to pick again later.\r\n" +
                "- Row 1 holds the column names and column A the rowid (row number). These two cannot be edited directly.\r\n" +
                "- Edit cells, type into an empty row below, or delete rows, then press Ctrl+S to write to the database.\r\n" +
                "    You are asked to confirm the counts first, and on the first write the original file is copied to \"filename.bak\".\r\n" +
                "- Switch tables with \"Table:\" on the top toolbar.\r\n" +
                "- Empty cells are written as NULL. For formulas, the result is written.\r\n" +
                "- Views and tables without a rowid are read-only. Use F12 to export them to CSV or Excel.\r\n\r\n" +
                "■ Rows and columns\r\n" +
                "- Insert and delete rows and columns from the right-click menu or the Rows and columns menu.\r\n" +
                "- The default is 65,536 rows × 256 columns. Change it in Rows and columns → Row limit and columns.\r\n" +
                "- Sort from the Data menu. Without a selection, all rows except the first (header) row are sorted." },
            new string[] { "Formats and borders",
                "Select a range first, then press a toolbar button.\r\n\r\n" +
                "■ Text\r\n" +
                "- Font and size … choose in the two boxes at the left, or type and press Enter. Rows with large text get taller automatically.\r\n" +
                "- B / I / U … bold / italic / underline (Ctrl+B / Ctrl+I / Ctrl+U)\r\n" +
                "- Font color … the button applies the last color; ▼ shows the color list\r\n\r\n" +
                "■ Cells\r\n" +
                "- Fill … cell background color\r\n" +
                "- Borders … all borders / outline / thick outline / bottom, top, left, right / no border\r\n" +
                "    \"All borders\" followed by \"Thick outline\" gives a table with thin inner lines and a thick frame.\r\n" +
                "- Clear formats … removes colors, text styles and borders at once.\r\n\r\n" +
                "■ View\r\n" +
                "- Zoom from 50% to 300% with − / + (or Ctrl+mouse wheel).\r\n" +
                "- Click the \"100%\" label to choose a zoom from a list.\r\n" +
                "\r\n■ Character count\r\n" +
                "- The number of characters in the selection is always shown at the bottom right.\r\n" +
                "- Data → Character count shows characters without spaces and totals for the whole sheet.\r\n" +
                "\r\n■ Gridlines\r\n" +
                "- The grid icon at the right of the top toolbar, or View → Show gridlines, hides the light cell lines.\r\n" +
                "- Borders you drew stay visible, so you can check a print-like look. The setting is kept next time.\r\n" +
                "\r\n■ Dark mode\r\n" +
                "- The moon icon at the right of the top toolbar, or View → Dark mode, switches to a black background.\r\n" +
                "- It looks like a command prompt: black background and monospaced text. The setting is kept next time.\r\n" +
                "- Cells with black text are shown in a light color on the dark background (the data does not change)." },
            new string[] { "Formulas",
                "Formulas start with =.  Example: =SUM(B2:B10)*1.1\r\n\r\n" +
                "■ Operators\r\n" +
                "  + - * / ^ %    & (join text)    = <> < > <= >=\r\n\r\n" +
                "■ Cell references\r\n" +
                "  A1 … shifts with the destination when copied (relative)\r\n" +
                "  $A$1 … does not shift when copied (absolute). Press F4 while editing a formula to toggle.\r\n" +
                "  A1:C5 … a range\r\n\r\n" +
                "■ Functions\r\n" +
                "  Aggregate  SUM AVERAGE MIN MAX MEDIAN PRODUCT COUNT COUNTA COUNTIF SUMIF\r\n" +
                "  Logic      IF AND OR NOT IFERROR\r\n" +
                "  Math       ROUND ROUNDUP ROUNDDOWN INT ABS SQRT POWER MOD PI\r\n" +
                "  Text       LEN LEFT RIGHT MID UPPER LOWER TRIM CONCAT SUBSTITUTE FIND VALUE\r\n" +
                "  Lookup     VLOOKUP\r\n" +
                "  Date       TODAY NOW\r\n\r\n" +
                "■ Errors\r\n" +
                "  #DIV/0! … divided by 0       #VALUE! … calculated with something that is not a number\r\n" +
                "  #NAME?  … unknown function   #REF!   … the referenced cell was deleted\r\n" +
                "  #N/A    … not found          #CIRC!  … the formula refers to itself\r\n\r\n" +
                "■ Handy keys\r\n" +
                "  Alt+=  AutoSum             Ctrl+D / Ctrl+R  Fill down / right\r\n" +
                "  Ctrl+` Show formulas       F9  Recalculate" },
            new string[] { "Macros",
                "■ Record and reuse\r\n" +
                "1. Choose Macro → Start / stop recording\r\n" +
                "2. Type into cells, apply formats, and so on\r\n" +
                "3. Choose the same menu again; the macro is saved with a name such as Macro1\r\n" +
                "4. Press Alt+F8 and pick it from the list to run it\r\n\r\n" +
                "■ Write your own (Alt+F11)\r\n" +
                "You can write macros much like Excel VBA. Put the cursor inside a Sub and press F5 to run it.\r\n\r\n" +
                "    Sub Example()\r\n" +
                "        For i = 2 To LastRow(1)\r\n" +
                "            If Cells(i, 4).Value >= 500 Then\r\n" +
                "                Cells(i, 4).Font.Bold = True\r\n" +
                "                Cells(i, 4).Interior.Color = RGB(255, 245, 157)\r\n" +
                "            End If\r\n" +
                "        Next\r\n" +
                "        Range(\"A1:E1\").SetBorder(\"thick\")\r\n" +
                "        MsgBox \"Done\"\r\n" +
                "    End Sub\r\n\r\n" +
                "■ What you can use\r\n" +
                "  Range(\"A1:B3\")  Cells(row, col)  ActiveCell  Selection\r\n" +
                "  .Value  .Formula  .Text  .Row  .Column  .Offset(rows, cols)  .End(xlUp)\r\n" +
                "  .Font.Bold / .Italic / .Underline / .Color / .Name / .Size    .Interior.Color    RGB(r, g, b)\r\n" +
                "  .SetBorder(\"all\")  … all outline thick top bottom left right none\r\n" +
                "  .ClearContents  .ClearFormats  .Select\r\n" +
                "  Rows.Count  LastRow(col)  InsertRows row, count  DeleteRows row, count\r\n" +
                "  MsgBox  InputBox  For / If / Do and other statements\r\n\r\n" +
                "■ Notes\r\n" +
                "- Some VBA features, such as Worksheets and Application, are not available.\r\n" +
                "- An endless loop freezes the app. Save before running a new macro.\r\n" +
                "- Macros are saved in YuuriEditor.macros.vb next to the exe.\r\n" +
                "- Do not run macros from other people without reading them first." },
            new string[] { "Code",
                "HTML / Python / C code is colored automatically and shown in a monospaced font.\r\n\r\n" +
                "- Code files (.html .py .c .js etc.) are opened with one line per cell in column A, without splitting at commas.\r\n" +
                "- Pasted code also goes into column A, one line per cell.\r\n" +
                "- Column A widens automatically to fit the longest line.\r\n" +
                "- Saving writes the file back exactly as it was (no quotes are added).\r\n" +
                "- A font color you set yourself takes priority.\r\n" +
                "- Turn it off with View → Color code automatically.\r\n\r\n" +
                "The language is detected line by line; lines that cannot be detected use the language of the code line above.\r\n" +
                "Comments and strings that span several lines are detected separately for each line." },
            new string[] { "Shortcuts",
                "■ Move and select\r\n" +
                "  Ctrl+Arrow             Move to the edge of the data\r\n" +
                "  Ctrl+Shift+Arrow       Select to the edge of the data\r\n" +
                "  Ctrl+Home / Ctrl+End   First / last data cell\r\n" +
                "  Ctrl+Space / Shift+Space  Select the whole column / row\r\n" +
                "  Drag column headers    Select several columns (Shift+click also works)\r\n" +
                "  Ctrl+A                 Select all\r\n" +
                "  F5 / Ctrl+G            Go to a cell address\r\n" +
                "  Shift+Enter / Shift+Tab  Move up / left\r\n\r\n" +
                "■ Edit\r\n" +
                "  F2                     Edit the cell\r\n" +
                "  BackSpace              Clear the cell and start editing\r\n" +
                "  Delete                 Clear\r\n" +
                "  Ctrl+Enter             Enter the same value in every selected cell\r\n" +
                "  Ctrl+Z / Ctrl+Y        Back / Forward\r\n" +
                "  Ctrl+C / X / V         Copy / cut / paste\r\n" +
                "  Ctrl+Shift+V           Paste values only\r\n" +
                "  Ctrl+D / Ctrl+R        Fill down / right\r\n" +
                "  Ctrl+; / Ctrl+:        Today's date / current time\r\n" +
                "  Alt+=                  AutoSum\r\n" +
                "  Ctrl++ / Ctrl+-        Insert / delete rows (columns when whole columns are selected)\r\n" +
                "  Ctrl+B / I / U         Bold / italic / underline\r\n\r\n" +
                "■ Other\r\n" +
                "  Ctrl+F / Ctrl+H        Find and replace\r\n" +
                "  F3 / Shift+F3          Find next / previous\r\n" +
                "  Ctrl+N / O / S / F12   New / open / save / save as\r\n" +
                "  Ctrl+mouse wheel       Zoom in / out\r\n" +
                "  Alt+F8 / Alt+F11       Run / edit macros\r\n" +
                "  F1                     Functions" },
        };
        static string[][] HelpPages { get { return L.En ? HelpPagesEn : HelpPagesJa; } }
        void ShowHelp()
        {
            grid.EndEdit();
            if (helpForm == null || helpForm.IsDisposed)
            {
                Form f = new Form();
                f.Text = App + L.T(" の使い方"); f.Font = Font; f.Icon = AppIcon(); f.ShowInTaskbar = false; f.KeyPreview = true;
                f.StartPosition = FormStartPosition.Manual;
                f.ClientSize = new Size((int)(680 * scale), (int)(520 * scale));
                f.MinimumSize = new Size((int)(420 * scale), (int)(300 * scale));
                TabControl tabs = new TabControl(); tabs.Dock = DockStyle.Fill;
                foreach (string[] pg in HelpPages)
                {
                    TabPage tp = new TabPage(pg[0]);
                    TextBox tb = new TextBox();
                    tb.Multiline = true; tb.ReadOnly = true; tb.Dock = DockStyle.Fill; tb.ScrollBars = ScrollBars.Vertical; tb.WordWrap = true;
                    tb.BackColor = Color.White; tb.BorderStyle = BorderStyle.None; tb.Font = new Font("MS Gothic", 10.5f);
                    tb.Text = pg[1]; tb.TabStop = false;
                    tp.Padding = new Padding((int)(10 * scale)); tp.BackColor = Color.White;
                    tp.Controls.Add(tb);
                    tabs.TabPages.Add(tp);
                }
                f.Controls.Add(tabs);
                f.KeyDown += delegate(object o, KeyEventArgs e) { if (e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; f.Hide(); } };
                f.FormClosing += delegate(object o, FormClosingEventArgs e) { if (e.CloseReason == CloseReason.UserClosing) { e.Cancel = true; f.Hide(); } };
                helpForm = f;
            }
            if (!helpForm.Visible)
            {
                helpForm.Location = new Point(Left + (int)(80 * scale), Top + (int)(80 * scale));
                helpForm.Show(this);
            }
            helpForm.Activate();
        }
        Bitmap Swatch(int argb, bool letter)
        {
            int n = Math.Max(16, (int)(16 * scale));
            Bitmap b = new Bitmap(n, n);
            using (Graphics g = Graphics.FromImage(b))
            {
                g.Clear(Color.Transparent);
                if (letter)
                {
                    using (Font f = new Font("Arial", n * 0.62f, FontStyle.Bold, GraphicsUnit.Pixel))
                    using (StringFormat sf = new StringFormat())
                    {
                        sf.Alignment = StringAlignment.Center;
                        g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAlias;
                        using (Brush ab = new SolidBrush(dark ? Color.Gainsboro : Color.Black)) g.DrawString("A", f, ab, new RectangleF(0, -n * 0.06f, n, n * 0.75f), sf);
                    }
                    using (Brush br = new SolidBrush(Color.FromArgb(argb))) g.FillRectangle(br, 1, n - n / 4 - 1, n - 2, n / 4);
                }
                else
                {
                    Rectangle rc = new Rectangle(1, 1, n - 3, n - 3);
                    if (argb == 0) { g.FillRectangle(Brushes.White, rc); g.DrawLine(Pens.Red, rc.Left, rc.Bottom, rc.Right, rc.Top); }
                    else using (Brush br = new SolidBrush(Color.FromArgb(argb))) g.FillRectangle(br, rc);
                    g.DrawRectangle(Pens.Gray, rc);
                }
            }
            return b;
        }
        void PickColor(bool fill, int argb)
        {
            if (fill) { lastBg = argb; bgBtn.Image = Swatch(argb, false); }
            else { lastFg = argb; fgBtn.Image = Swatch(argb, true); }
            Format(fill ? 4 : 3, argb);
        }
        ToolStripSplitButton ColorButton(bool fill, string[] names, uint[] cols)
        {
            ToolStripSplitButton sb = new ToolStripSplitButton();
            sb.DisplayStyle = ToolStripItemDisplayStyle.ImageAndText;
            sb.Text = fill ? L.T("塗りつぶし") : L.T("文字色");
            sb.ToolTipText = fill ? L.T("セルを塗りつぶす (▼ で色を選択)") : L.T("文字に色を付ける (▼ で色を選択)");
            sb.Image = Swatch(fill ? lastBg : lastFg, !fill);
            sb.ButtonClick += delegate { Format(fill ? 4 : 3, fill ? lastBg : lastFg); };
            for (int i = 0; i < names.Length; i++)
            {
                int argb = unchecked((int)(0xFF000000u | cols[i]));
                ToolStripMenuItem it = new ToolStripMenuItem(names[i], Swatch(argb, false));
                it.Click += delegate { PickColor(fill, argb); };
                sb.DropDownItems.Add(it);
            }
            sb.DropDownItems.Add(new ToolStripSeparator());
            ToolStripMenuItem none = new ToolStripMenuItem(fill ? L.T("塗りつぶしなし") : L.T("自動 (黒)"), Swatch(0, false));
            none.Click += delegate { Format(fill ? 4 : 3, 0); };
            sb.DropDownItems.Add(none);
            ToolStripMenuItem more = new ToolStripMenuItem(L.T("その他の色..."));
            more.Click += delegate
            {
                using (ColorDialog d = new ColorDialog())
                {
                    d.FullOpen = true;
                    if (d.ShowDialog(this) == DialogResult.OK) PickColor(fill, d.Color.ToArgb() | unchecked((int)0xFF000000));
                }
            };
            sb.DropDownItems.Add(more);
            return sb;
        }
        ToolStripButton StyleButton(string text, FontStyle fs, string tip, int what)
        {
            ToolStripButton b = new ToolStripButton(text);
            b.DisplayStyle = ToolStripItemDisplayStyle.Text;
            b.Font = new Font("Times New Roman", 11f, fs);
            b.ToolTipText = tip; b.AutoSize = false;
            b.Size = new Size((int)(30 * scale), (int)(26 * scale));
            b.Click += delegate { Format(what, 0); };
            return b;
        }
        ToolStrip BuildToolbar()
        {
            ToolStrip ts = new ToolStrip();
            ts.GripStyle = ToolStripGripStyle.Hidden;
            ts.ImageScalingSize = new Size(Math.Max(16, (int)(16 * scale)), Math.Max(16, (int)(16 * scale)));
            ts.Padding = new Padding(4, 1, 4, 1);
            fontBox = new ToolStripComboBox();
            fontBox.AutoSize = false; fontBox.Width = (int)(132 * scale); fontBox.DropDownWidth = (int)(230 * scale);
            fontBox.ToolTipText = L.T("フォント (選択範囲に適用)"); fontBox.Items.Add(DefFont); fontBox.Text = DefFont; fontBox.MaxDropDownItems = 24;
            fontBox.DropDown += delegate
            {
                if (fontsLoaded) return;
                fontsLoaded = true;
                string cur = fontBox.Text;
                List<string> names = new List<string>();
                using (System.Drawing.Text.InstalledFontCollection ifc = new System.Drawing.Text.InstalledFontCollection())
                    foreach (FontFamily ff in ifc.Families) { if (ff.Name.Length > 0 && ff.Name[0] != '@') names.Add(ff.Name); ff.Dispose(); }
                syncingFont = true;
                try { fontBox.Items.Clear(); fontBox.Items.AddRange(names.ToArray()); fontBox.Text = cur; }
                finally { syncingFont = false; }
            };
            fontBox.SelectedIndexChanged += delegate { if (!syncingFont && fontBox.SelectedItem != null) FormatFont(fontBox.SelectedItem.ToString(), 0); };
            fontBox.KeyDown += delegate(object o, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; FormatFont(fontBox.Text.Trim(), 0); }
                else if (e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; grid.Focus(); SyncBar(); }
            };
            sizeBox = new ToolStripComboBox();
            sizeBox.AutoSize = false; sizeBox.Width = (int)(52 * scale); sizeBox.ToolTipText = L.T("文字サイズ (選択範囲に適用)"); sizeBox.MaxDropDownItems = 20;
            foreach (int z in new int[] { 6, 8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72 }) sizeBox.Items.Add(z.ToString());
            sizeBox.Text = "10";
            sizeBox.SelectedIndexChanged += delegate { if (!syncingFont && sizeBox.SelectedItem != null) ApplySizeText(sizeBox.SelectedItem.ToString()); };
            sizeBox.KeyDown += delegate(object o, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; ApplySizeText(sizeBox.Text); }
                else if (e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; grid.Focus(); SyncBar(); }
            };
            ts.Items.Add(fontBox); ts.Items.Add(sizeBox);
            ts.Items.Add(new ToolStripSeparator());
            ts.Items.Add(StyleButton("B", FontStyle.Bold, L.T("太字 (Ctrl+B)"), 0));
            ts.Items.Add(StyleButton("I", FontStyle.Italic, L.T("斜体 (Ctrl+I)"), 1));
            ts.Items.Add(StyleButton("U", FontStyle.Underline, L.T("下線 (Ctrl+U)"), 2));
            ts.Items.Add(new ToolStripSeparator());
            fgBtn = ColorButton(false,
                new string[] { L.T("黒"), L.T("赤"), L.T("オレンジ"), L.T("緑"), L.T("青"), L.T("紫"), L.T("茶"), L.T("灰色"), L.T("白") },
                new uint[] { 0x000000, 0xE53935, 0xF57C00, 0x2E7D32, 0x1E63D0, 0x8E24AA, 0x795548, 0x757575, 0xFFFFFF });
            bgBtn = ColorButton(true,
                new string[] { L.T("薄い黄"), L.T("薄い緑"), L.T("薄い青"), L.T("薄い赤"), L.T("薄いオレンジ"), L.T("薄い紫"), L.T("薄い灰色"), L.T("黄"), L.T("緑"), L.T("青"), L.T("赤"), L.T("黒") },
                new uint[] { 0xFFF59D, 0xC8E6C9, 0xBBDEFB, 0xFFCDD2, 0xFFE0B2, 0xE1BEE7, 0xE0E0E0, 0xFFEB3B, 0x66BB6A, 0x42A5F5, 0xEF5350, 0x212121 });
            ts.Items.Add(fgBtn); ts.Items.Add(bgBtn); ts.Items.Add(BorderButton());
            ts.Items.Add(new ToolStripSeparator());
            ToolStripButton clr = new ToolStripButton(L.T("書式クリア"));
            clr.ToolTipText = L.T("選択範囲の色・太字・斜体・下線・罫線を消す");
            clr.Click += delegate { Format(5, 0); };
            ts.Items.Add(clr);
            ts.Items.Add(new ToolStripSeparator());
            ToolStripButton zo = new ToolStripButton(L.T("－")); zo.ToolTipText = L.T("縮小 (Ctrl+ホイール下)"); zo.Click += delegate { Zoom(-1); };
            zoomLabel = new ToolStripDropDownButton("100%");
            zoomLabel.ToolTipText = L.T("表示倍率を選ぶ (Ctrl+マウスホイールでも変えられます)");
            foreach (int z in new int[] { 50, 75, 90, 100, 110, 125, 150, 200, 300 })
            {
                int zz = z;
                zoomLabel.DropDownItems.Add(new ToolStripMenuItem(zz + "%", null, delegate { SetZoom(zz); }));
            }
            ToolStripButton zi = new ToolStripButton(L.T("＋")); zi.ToolTipText = L.T("拡大 (Ctrl+ホイール上)"); zi.Click += delegate { Zoom(1); };
            ts.Items.Add(new ToolStripLabel(L.T("表示")));
            ts.Items.Add(zo); ts.Items.Add(zoomLabel); ts.Items.Add(zi);
            ts.Items.Add(new ToolStripSeparator());
            ToolStripButton help = new ToolStripButton(L.T("？ ヘルプ")); help.ToolTipText = L.T("使い方を表示する"); help.Click += delegate { ShowHelp(); };
            ts.Items.Add(help);
            return ts;
        }

        void Grid_CellFormatting(object s, DataGridViewCellFormattingEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
            CellFmt cf;
            if (fmts.Count > 0 && fmts.TryGetValue(Sheet.Key(e.RowIndex, e.ColumnIndex), out cf))
            {
                int st = (cf.B ? 1 : 0) | (cf.I ? 2 : 0) | (cf.U ? 4 : 0);
                if (cf.Fn != null || cf.Sz > 0) e.CellStyle.Font = CellFont(cf, st);
                else if (st != 0) e.CellStyle.Font = StyleFont(st);
                bool hasFg = cf.Fg != 0 && !(dark && cf.Bg == 0 && (cf.Fg & 0xFFFFFF) == 0);   // 黒背景では「黒い文字」の指定を既定の文字色として扱う
                Color fc = hasFg ? Color.FromArgb(cf.Fg) : cFore;
                if (cf.Bg != 0)
                {
                    Color bc = Color.FromArgb(cf.Bg);
                    e.CellStyle.BackColor = bc; e.CellStyle.SelectionBackColor = Blend(bc, Color.FromArgb(120, 170, 235));
                    // 塗りつぶしたセルは、背景の明るさに合わせて読める色にする
                    if (!hasFg && dark) { fc = (bc.R * 299 + bc.G * 587 + bc.B * 114) / 1000 > 140 ? Color.Black : cFore; hasFg = true; }
                }
                if (hasFg) { e.CellStyle.ForeColor = fc; e.CellStyle.SelectionForeColor = fc; }
            }
            if (bigSel && e.RowIndex >= bR1 && e.RowIndex <= bR2 && e.ColumnIndex >= bC1 && e.ColumnIndex <= bC2)
                e.CellStyle.BackColor = e.CellStyle.SelectionBackColor;
            if (showFormulas || (e.RowIndex == editR && e.ColumnIndex == editC)) return;
            string raw = sheet.Raw(e.RowIndex, e.ColumnIndex);
            if (raw == null) return;
            object v = sheet.Eval(e.RowIndex, e.ColumnIndex);
            if (Sheet.IsFormula(raw)) { e.Value = Sheet.Fmt(v); e.FormattingApplied = true; }
            else if (raw[0] == '\'') { e.Value = raw.Substring(1); e.FormattingApplied = true; }
            if (v is double) e.CellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            else if (v is bool) e.CellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            else if (v is Err) { e.CellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter; Color ec = dark ? Color.FromArgb(255, 110, 110) : Color.Firebrick; e.CellStyle.ForeColor = ec; e.CellStyle.SelectionForeColor = ec; }
        }
        void Grid_RowPostPaint(object s, DataGridViewRowPostPaintEventArgs e)
        {
            Rectangle rc = new Rectangle(e.RowBounds.Left, e.RowBounds.Top, grid.RowHeadersWidth - (int)(6 * scale), e.RowBounds.Height);
            TextRenderer.DrawText(e.Graphics, (e.RowIndex + 1).ToString(), grid.Font, rc, grid.RowHeadersDefaultCellStyle.ForeColor,
                TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
        }
        // ---- 列見出しでの列の選択: クリックで 1 列、ドラッグや Shift+クリックで続いた複数の列
        bool colDragging; int colAnchor = -1, colLast = -1;
        System.Windows.Forms.Timer colTimer;
        int HeaderColumnAt(int x)
        {
            int right = grid.ClientSize.Width - (grid.Controls.Count > 0 ? SystemInformation.VerticalScrollBarWidth : 0) - 2;
            x = Math.Max(grid.RowHeadersWidth + 1, Math.Min(right, x));
            DataGridView.HitTestInfo h = grid.HitTest(x, Math.Max(1, grid.ColumnHeadersHeight / 2));
            return h.ColumnIndex;
        }
        internal void SelectColumns(int a, int b)
        {
            int c1 = Math.Min(a, b), c2 = Math.Max(a, b);
            colLast = b;
            SelectRect(0, c1, rows - 1, c2);
            Msg(c1 == c2 ? Sheet.ColName(c1) + L.T(" 列を選択") : Sheet.ColName(c1) + ":" + Sheet.ColName(c2) + L.T(" 列を選択 (") + (c2 - c1 + 1) + L.T(" 列)"));
        }
        internal bool ColHead_MouseDown(MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Left) return false;
            DataGridView.HitTestInfo h = grid.HitTest(e.X, e.Y);
            if (h.Type != DataGridViewHitTestType.ColumnHeader || h.ColumnIndex < 0) return false;
            // 見出しの境目 (列幅を変える場所) はそのまま Windows に任せる
            Rectangle hr = grid.GetCellDisplayRectangle(h.ColumnIndex, -1, false);
            int edge = Math.Max(3, (int)(4 * scale));
            if (e.X >= hr.Right - edge || (h.ColumnIndex > 0 && e.X <= hr.Left + edge)) return false;
            grid.EndEdit();
            int col = h.ColumnIndex;
            if ((ModifierKeys & Keys.Shift) != 0 && colAnchor >= 0 && colAnchor < cols)
            {
                SelectColumns(colAnchor, col);
            }
            else
            {
                colAnchor = col;
                int top = Math.Max(0, grid.FirstDisplayedScrollingRowIndex);
                grid.ClearSelection();
                grid.CurrentCell = Cell(col, top);
                SelectColumns(col, col);
            }
            colDragging = true;
            grid.Capture = true;
            if (colTimer == null)
            {
                colTimer = new System.Windows.Forms.Timer(); colTimer.Interval = 60;
                colTimer.Tick += delegate { ColAutoScroll(); };
            }
            colTimer.Start();
            return true;
        }
        internal bool ColHead_MouseMove(MouseEventArgs e)
        {
            if (!colDragging) return false;
            int c = HeaderColumnAt(e.X);
            if (c >= 0 && c != colLast) SelectColumns(colAnchor, c);
            return true;
        }
        internal bool ColHead_MouseUp(MouseEventArgs e)
        {
            if (!colDragging) return false;
            colDragging = false; grid.Capture = false;
            if (colTimer != null) colTimer.Stop();
            return true;
        }
        // 左右の端までドラッグしたら、横にスクロールしながら選択を広げる
        void ColAutoScroll()
        {
            if (!colDragging || (MouseButtons & MouseButtons.Left) == 0) { colDragging = false; grid.Capture = false; colTimer.Stop(); return; }
            Point pt = grid.PointToClient(Cursor.Position);
            int right = grid.ClientSize.Width - SystemInformation.VerticalScrollBarWidth;
            try
            {
                int fc = grid.FirstDisplayedScrollingColumnIndex;
                if (pt.X > right - 4 && fc >= 0 && fc + 1 < grid.ColumnCount) grid.FirstDisplayedScrollingColumnIndex = fc + 1;
                else if (pt.X < grid.RowHeadersWidth && fc > 0) grid.FirstDisplayedScrollingColumnIndex = fc - 1;
            }
            catch (Exception) { }
            int c = HeaderColumnAt(pt.X);
            if (c >= 0 && c != colLast) SelectColumns(colAnchor, c);
        }
        void EditText_Changed(object s, EventArgs e)
        {
            Control c = (Control)s;
            if (grid.IsCurrentCellInEditMode && c.Focused) fxBox.Text = c.Text;
        }
        TextBoxBase ActiveText()
        {
            if (fxBox.Focused) return fxBox;
            if (nameBox.Focused) return nameBox;
            if (grid.IsCurrentCellInEditMode) return grid.EditingControl as TextBoxBase;
            return null;
        }
        void Grid_KeyDown(object s, KeyEventArgs e)
        {
            bool done = true;
            if (e.KeyCode == Keys.Delete && !e.Control) ClearSel();
            else if (e.Control && !e.Shift && !e.Alt)
            {
                switch (e.KeyCode)
                {
                    case Keys.C: Copy(false); break;
                    case Keys.X: Copy(true); break;
                    case Keys.V: Paste(); break;
                    case Keys.Z: DoUndo(); break;
                    case Keys.Y: DoRedo(); break;
                    case Keys.D: Fill(true); break;
                    case Keys.R: Fill(false); break;
                    case Keys.H: ShowFind(); break;
                    default: done = false; break;
                }
            }
            else done = false;
            if (done) { e.Handled = true; e.SuppressKeyPress = true; }
        }
        // ---- Excel 互換ショートカット
        [DllImport("user32.dll")] static extern uint MapVirtualKey(uint code, uint type);
        static char KeyChar(Keys k) { return (int)k >= 186 ? (char)(MapVirtualKey((uint)k, 2) & 0x7FFF) : '\0'; }
        static readonly Regex AbsRx = new Regex(@"(\$?)([A-Za-z]{1,3})(\$?)(\d+)");

        bool Has(int r, int c) { return sheet.Raw(r, c) != null; }
        internal bool InGrid(int r, int c) { return r >= 0 && c >= 0 && r < rows && c < cols; }
        internal void Edge(ref int r, ref int c, int dr, int dc)
        {
            int nr = r + dr, nc = c + dc;
            if (!InGrid(nr, nc)) return;
            if (Has(r, c) && Has(nr, nc)) { while (InGrid(nr + dr, nc + dc) && Has(nr + dr, nc + dc)) { nr += dr; nc += dc; } }
            else { while (!Has(nr, nc) && InGrid(nr + dr, nc + dc)) { nr += dr; nc += dc; } }
            r = nr; c = nc;
        }
        internal void SelectRect(int r1, int c1, int r2, int c2)
        {
            int ra = Math.Min(r1, r2), rb = Math.Max(r1, r2), ca = Math.Min(c1, c2), cb = Math.Max(c1, c2);
            selecting = true;
            try
            {
                grid.ClearSelection();
                bigSel = (long)(rb - ra + 1) * (cb - ca + 1) > 3000;
                if (bigSel)
                {
                    bR1 = ra; bC1 = ca; bR2 = rb; bC2 = cb;
                    if (grid.CurrentCell != null) grid.CurrentCell.Selected = true;
                    grid.Invalidate();
                }
                else for (int r = ra; r <= rb; r++) for (int c = ca; c <= cb; c++) Cell(c, r).Selected = true;
            }
            finally { selecting = false; }
            UpdateStatus();
        }
        void GoTo(int r, int c, bool extend)
        {
            if (!InGrid(r, c)) return;
            EnsureRows(r);
            if (!extend) { grid.CurrentCell = Cell(c, r); return; }
            int ar, ac;
            if (!grid.GetAnchor(out ar, out ac)) { ar = anchorR; ac = anchorC; }
            selecting = true;
            try { grid.MoveKeepAnchor(c, r); } finally { selecting = false; }
            SelectRect(ar, ac, r, c);
        }
        void ToggleAbs(TextBoxBase tb)
        {
            string t = tb.Text;
            if (tb == null || !t.StartsWith("=", StringComparison.Ordinal)) return;
            int pos = tb.SelectionStart;
            foreach (Match m in AbsRx.Matches(t))
            {
                if (pos < m.Index || pos > m.Index + m.Length) continue;
                bool ac = m.Groups[1].Length > 0, ar = m.Groups[3].Length > 0, nc, nr;
                if (!ac && !ar) { nc = true; nr = true; } else if (ac && ar) { nc = false; nr = true; }
                else if (!ac && ar) { nc = true; nr = false; } else { nc = false; nr = false; }
                string rep = (nc ? "$" : "") + m.Groups[2].Value + (nr ? "$" : "") + m.Groups[4].Value;
                tb.Text = t.Substring(0, m.Index) + rep + t.Substring(m.Index + m.Length);
                tb.SelectionStart = m.Index + rep.Length;
                return;
            }
        }
        void FillSelection(string v)
        {
            int r1, c1, r2, c2;
            if (!SelBounds(out r1, out c1, out r2, out c2)) return;
            int r0 = grid.CurrentCell.RowIndex, c0 = grid.CurrentCell.ColumnIndex;
            List<Change> ch = new List<Change>();
            for (int r = r1; r <= r2; r++) for (int c = c1; c <= c2; c++)
                    AddChange(ch, r, c, Sheet.IsFormula(v) ? Refs.Shift(v, r - r0, c - c0) : v);
            Apply(ch);
        }
        void AutoSum()
        {
            int r = grid.CurrentCell.RowIndex, c = grid.CurrentCell.ColumnIndex, k = r - 1;
            while (k >= 0 && sheet.Eval(k, c) is double) k--;
            if (k < r - 1) { SetCell(r, c, "=SUM(" + Sheet.ColName(c) + (k + 2) + ":" + Sheet.ColName(c) + r + ")"); return; }
            k = c - 1;
            while (k >= 0 && sheet.Eval(r, k) is double) k--;
            if (k < c - 1) { SetCell(r, c, "=SUM(" + Sheet.ColName(k + 1) + (r + 1) + ":" + Sheet.ColName(c - 1) + (r + 1) + ")"); return; }
            Msg(L.T("合計する数値が上にも左にもありません"));
        }
        public bool OnCmdKey(Keys kd)
        {
            if (fillDragging && (kd & Keys.KeyCode) == Keys.Escape) { EndFillDrag(); Msg(L.T("連続データの入力を取り消しました")); return true; }
            if (grid.CurrentCell == null) return false;
            Keys k = kd & Keys.KeyCode;
            bool ctrl = (kd & Keys.Control) != 0, shift = (kd & Keys.Shift) != 0, alt = (kd & Keys.Alt) != 0;
            char ch = KeyChar(k);
            bool jis = KeyChar(Keys.Oem1) == ':';
            bool kDate = ctrl && !alt && !shift && ch == ';';
            bool kTime = ctrl && !alt && (ch == ':' || (ch == ';' && shift && !jis));
            bool kIns = ctrl && !alt && ((ch == ';' && shift && jis) || (ch == '=' && shift && !jis) || k == Keys.Add);
            bool kDel = ctrl && !alt && !shift && (ch == '-' || k == Keys.Subtract);
            bool kSum = alt && !ctrl && ((ch == '=' && !jis) || (ch == '-' && shift && jis));
            bool kShow = ctrl && !alt && ((ch == '`' && !jis) || (ch == '@' && shift && jis));
            string stamp = kDate ? DateTime.Now.ToString("yyyy/M/d") : kTime ? DateTime.Now.ToString("H:mm") : null;
            int r = grid.CurrentCell.RowIndex, c = grid.CurrentCell.ColumnIndex;

            if (grid.IsCurrentCellInEditMode)
            {
                TextBoxBase tb = grid.EditingControl as TextBoxBase;
                if (tb == null) return false;
                if (stamp != null) { tb.SelectedText = stamp; return true; }
                if (kd == Keys.F4) { ToggleAbs(tb); return true; }
                if (k == Keys.Enter && ctrl && !alt)
                {
                    string v = tb.Text;
                    grid.EndEdit();
                    FillSelection(v);
                    return true;
                }
                if (k == Keys.Enter && shift && !alt) { grid.EndEdit(); GoTo(Math.Max(0, r - 1), c, false); return true; }
                return false;
            }
            if (!grid.Focused && !testMode) return false;

            if (stamp != null) { SetCell(r, c, stamp); return true; }
            if (kIns || kDel)
            {
                int r1, c1, r2, c2; SelBounds(out r1, out c1, out r2, out c2);
                bool wholeCol = r1 == 0 && r2 == rows - 1 && !(c1 == 0 && c2 == cols - 1);
                Structure(!wholeCol, kIns);
                return true;
            }
            if (kSum) { AutoSum(); return true; }
            if (kShow) { showFormulas = !showFormulas; grid.Invalidate(); Msg(showFormulas ? L.T("数式を表示しています (もう一度押すと結果表示に戻ります)") : ""); return true; }
            if (ctrl && !alt && (k == Keys.Up || k == Keys.Down || k == Keys.Left || k == Keys.Right))
            {
                Edge(ref r, ref c, k == Keys.Up ? -1 : k == Keys.Down ? 1 : 0, k == Keys.Left ? -1 : k == Keys.Right ? 1 : 0);
                GoTo(r, c, shift);
                return true;
            }
            if (ctrl && !alt && k == Keys.End)
            {
                int ur, uc; sheet.Used(out ur, out uc);
                GoTo(Math.Max(0, ur), Math.Max(0, uc), shift);
                return true;
            }
            if (shift && !ctrl && !alt && (k == Keys.Left || k == Keys.Right) && colAnchor >= 0 && bigSel && bR1 == 0 && bR2 == rows - 1)
            {
                int nc = Math.Max(0, Math.Min(cols - 1, (colLast < 0 ? colAnchor : colLast) + (k == Keys.Right ? 1 : -1)));
                SelectColumns(colAnchor, nc);
                return true;
            }
            if (k == Keys.Space && (ctrl ^ shift) && !alt)
            {
                int r1, c1, r2, c2; SelBounds(out r1, out c1, out r2, out c2);
                if (ctrl) SelectRect(0, c1, rows - 1, c2); else SelectRect(r1, 0, r2, cols - 1);
                return true;
            }
            if (kd == (Keys.Shift | Keys.Enter)) { GoTo(Math.Max(0, r - 1), c, false); return true; }
            if (kd == Keys.Back)
            {
                grid.BeginEdit(false);
                TextBoxBase tb = grid.EditingControl as TextBoxBase;
                if (tb != null) tb.Text = "";
                return true;
            }
            if (kd == (Keys.Control | Keys.Shift | Keys.V)) { Paste(true); return true; }
            if (kd == (Keys.Control | Keys.B)) { Format(0, 0); return true; }
            if (kd == (Keys.Control | Keys.I)) { Format(1, 0); return true; }
            if (kd == (Keys.Control | Keys.U)) { Format(2, 0); return true; }
            if (ctrl && alt && !shift && (k == Keys.Add || ch == '=' || (ch == ';' && jis))) { Zoom(1); return true; }
            if (ctrl && alt && !shift && (k == Keys.Subtract || ch == '-')) { Zoom(-1); return true; }
            if (kd == (Keys.Alt | Keys.F8)) { ShowRunMacro(); return true; }
            if (kd == (Keys.Alt | Keys.F11)) { ShowMacroEditor(); return true; }
            if (kd == Keys.F3) { FindAgain(true); return true; }
            if (kd == (Keys.Shift | Keys.F3)) { FindAgain(false); return true; }
            if (kd == Keys.F12) { Save(true); return true; }
            if (kd == (Keys.Control | Keys.W) || kd == (Keys.Control | Keys.F4)) { Close(); return true; }
            if (kd == Keys.F5 || kd == (Keys.Control | Keys.G)) { nameBox.Focus(); nameBox.SelectAll(); return true; }
            if (kd == Keys.F9) { sheet.Invalidate(); grid.Invalidate(); UpdateStatus(); Msg(L.T("再計算しました")); return true; }
            return false;
        }
        void ShowShortcuts()
        {
            MessageBox.Show(this,
                L.T("【移動と選択】\n") +
                L.T("Ctrl+矢印\tデータの端へ移動\n") +
                L.T("Ctrl+Shift+矢印\tデータの端まで選択\n") +
                L.T("Ctrl+Home / Ctrl+End\t先頭 / データの最後のセルへ\n") +
                L.T("Ctrl+Space / Shift+Space\t列全体 / 行全体を選択\n") +
                L.T("列見出しをドラッグ\t複数の列を選択 (Shift+クリックでも可)\n") +
                L.T("Ctrl+A\tすべて選択\n") +
                L.T("F5 / Ctrl+G\tセル番地を指定してジャンプ\n") +
                L.T("Shift+Enter / Shift+Tab\t上 / 左へ移動\n\n") +
                L.T("【編集】\n") +
                L.T("F2\tセルを編集\n") +
                L.T("BackSpace\t内容を消して編集開始\n") +
                L.T("Ctrl+Enter\t入力中の内容を選択範囲すべてに入力\n") +
                L.T("F4 (数式の編集中)\t$ の付け方を切り替え\n") +
                L.T("Ctrl+;  /  Ctrl+:\t今日の日付 / 現在の時刻\n") +
                L.T("Alt+=  (Alt+Shift+-)\tオート SUM\n") +
                L.T("Ctrl+D / Ctrl+R\t下 / 右方向へコピー\n") +
                L.T("Ctrl+C / X / V\tコピー / 切り取り / 貼り付け\n") +
                L.T("Ctrl+Shift+V\t値のみ貼り付け\n") +
                L.T("Ctrl+Z / Ctrl+Y\t元に戻す / やり直し\n") +
                L.T("Ctrl++ / Ctrl+-\t行 (列全体を選択中は列) の挿入 / 削除\n") +
                L.T("Delete\tクリア\n") +
                L.T("Ctrl+B / Ctrl+I / Ctrl+U\t太字 / 斜体 / 下線\n\n") +
                L.T("【その他】\n") +
                L.T("Ctrl+F / Ctrl+H\t検索と置換\n") +
                L.T("F3 / Shift+F3\t次を検索 / 前を検索\n") +
                L.T("Ctrl+N / O / S / F12\t新規 / 開く / 保存 / 名前を付けて保存\n") +
                L.T("Ctrl+W\t閉じる\n") +
                L.T("Ctrl+` (Ctrl+Shift+@)\t数式の表示切り替え\n") +
                L.T("F9\t再計算\n") +
                L.T("Ctrl+ホイール / Ctrl+Alt+テンキー +-\t拡大 / 縮小\n") +
                L.T("Alt+F8 / Alt+F11\tマクロの実行 / 編集\n") +
                L.T("F1\t使える関数"),
                App + L.T(" - ショートカット一覧"), MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        void Fx_KeyDown(object s, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F4 && !e.Alt && !e.Control) { e.SuppressKeyPress = true; ToggleAbs(fxBox); return; }
            if (e.KeyCode == Keys.Enter && grid.CurrentCell != null)
            {
                e.SuppressKeyPress = true;
                int r = grid.CurrentCell.RowIndex, c = grid.CurrentCell.ColumnIndex;
                SetCell(r, c, fxBox.Text);
                if (r + 1 < rows) grid.CurrentCell = Cell(c, r + 1);
                grid.Focus();
            }
            else if (e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; SyncBar(); grid.Focus(); }
        }
        void Name_KeyDown(object s, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                int r, c; bool a, b;
                if (Refs.TryParse(nameBox.Text.Trim(), out r, out c, out a, out b) && r < rows && c < cols) { grid.CurrentCell = Cell(c, r); grid.Focus(); }
                else { Msg(L.T("セル番地が正しくありません (例: B12)")); SyncBar(); }
            }
            else if (e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; SyncBar(); grid.Focus(); }
        }

        // ---- 状態表示
        internal void Msg(string s) { stMsg.Text = s; }
        void UpdateTitle() { Text = (recording ? L.T("● マクロ記録中 - ") : "") + (modified ? "*" : "") + (path == null ? L.T("無題") : Path.GetFileName(path) + (dbPath != null ? " : " + dbTable : "")) + " - " + App; }
        void SyncBar()
        {
            if (grid.CurrentCell == null) return;
            int r = grid.CurrentCell.RowIndex, c = grid.CurrentCell.ColumnIndex;
            nameBox.Text = Sheet.ColName(c) + (r + 1);
            if (!fxBox.Focused) fxBox.Text = sheet.Raw(r, c) ?? "";
            if (fontBox != null && !fontBox.Focused && !sizeBox.Focused)
            {
                CellFmt cf = GetFmt(r, c);
                syncingFont = true;
                try
                {
                    fontBox.Text = cf != null && cf.Fn != null ? cf.Fn : DefFont;
                    sizeBox.Text = (cf != null && cf.Sz > 0 ? cf.Sz : DefSize).ToString(CultureInfo.InvariantCulture);
                }
                finally { syncingFont = false; }
            }
        }
        internal bool SelBounds(out int r1, out int c1, out int r2, out int c2)
        {
            r1 = c1 = r2 = c2 = 0;
            if (grid.CurrentCell == null) return false;
            if (bigSel) { r1 = bR1; c1 = bC1; r2 = bR2; c2 = bC2; return true; }
            if (grid.AreAllCellsSelected(false)) { r2 = rows - 1; c2 = cols - 1; return true; }
            r1 = r2 = grid.CurrentCell.RowIndex; c1 = c2 = grid.CurrentCell.ColumnIndex;
            foreach (DataGridViewCell cell in grid.SelectedCells)
            {
                if (cell.RowIndex < r1) r1 = cell.RowIndex; if (cell.RowIndex > r2) r2 = cell.RowIndex;
                if (cell.ColumnIndex < c1) c1 = cell.ColumnIndex; if (cell.ColumnIndex > c2) c2 = cell.ColumnIndex;
            }
            return true;
        }
        void UpdateStatus()
        {
            int r1, c1, r2, c2;
            if (!SelBounds(out r1, out c1, out r2, out c2)) { stSum.Text = ""; stChars.Text = ""; return; }
            bool single = r1 == r2 && c1 == c2;
            int cnt = 0, nn = 0; double sum = 0; long chars = 0;
            long area = (long)(r2 - r1 + 1) * (c2 - c1 + 1);
            if (area > sheet.Cells.Count)
            {
                List<long> keys = new List<long>(sheet.Cells.Keys);
                foreach (long k in keys)
                {
                    int r = Sheet.KeyR(k), c = Sheet.KeyC(k);
                    if (r < r1 || r > r2 || c < c1 || c > c2) continue;
                    object v = sheet.Eval(r, c);
                    if (v != null) { cnt++; chars += CountChars(sheet.Display(r, c)); }
                    if (v is double) { nn++; sum += (double)v; }
                }
            }
            else
            {
                for (int r = r1; r <= r2; r++) for (int c = c1; c <= c2; c++)
                    {
                        object v = sheet.Eval(r, c);
                        if (v != null) { cnt++; chars += CountChars(sheet.Display(r, c)); }
                        if (v is double) { nn++; sum += (double)v; }
                    }
            }
            stChars.Text = L.T("文字数: ") + chars.ToString("N0");
            stSum.Text = single ? "" : nn > 0
                ? L.T("データの個数: ") + cnt + L.T("    合計: ") + Sheet.FormatNum(sum) + L.T("    平均: ") + Sheet.FormatNum(Math.Round(sum / nn, 6))
                : (cnt > 0 ? L.T("データの個数: ") + cnt : "");
        }

        // ---- 編集
        void Touch()
        {
            langCache.Clear();
            if (!macroRunning) { int ur0, uc0; sheet.Used(out ur0, out uc0); if (ur0 < rows) EnsureRows(Math.Min(rows - 1, ur0 + 100)); }
            RebuildRowHeights(false);
            modified = true; UpdateTitle(); grid.Invalidate(); SyncBar(); UpdateStatus(); UpdateUndoButtons();
            AutoFitCode();
        }
        void Apply(List<Change> ch) { Apply(ch, null); }
        void Apply(List<Change> ch, List<FChange> fch)
        {
            ch.RemoveAll(delegate(Change x) { return (x.Old ?? "") == (x.New ?? ""); });
            if (fch != null) fch.RemoveAll(delegate(FChange x) { return CellFmt.Same(x.Old, x.New); });
            if (ch.Count == 0 && (fch == null || fch.Count == 0)) return;
            foreach (Change x in ch) { if (string.IsNullOrEmpty(x.New)) sheet.Cells.Remove(Sheet.Key(x.R, x.C)); else sheet.Cells[Sheet.Key(x.R, x.C)] = x.New; }
            if (fch != null) foreach (FChange x in fch) PutFmt(x.R, x.C, x.New);
            sheet.Invalidate();
            if (recording) RecordChanges(ch);
            UndoItem u = new UndoItem(); u.Changes = ch; u.FChanges = fch;
            undo.Push(u); redo.Clear();
            Touch();
        }
        void SetCell(int r, int c, string v)
        {
            List<Change> ch = new List<Change>();
            Change x = new Change(); x.R = r; x.C = c; x.Old = sheet.Raw(r, c); x.New = v;
            ch.Add(x);
            Apply(ch);
        }
        void AddChange(List<Change> ch, int r, int c, string v)
        {
            if (r < 0 || c < 0 || r >= rows || c >= cols) return;
            Change x = new Change(); x.R = r; x.C = c; x.Old = sheet.Raw(r, c); x.New = v;
            ch.Add(x);
        }
        void Revert(UndoItem u, bool isUndo)
        {
            if (u.Changes != null)
            {
                foreach (Change x in u.Changes)
                {
                    string v = isUndo ? x.Old : x.New;
                    if (string.IsNullOrEmpty(v)) sheet.Cells.Remove(Sheet.Key(x.R, x.C)); else sheet.Cells[Sheet.Key(x.R, x.C)] = v;
                }
            }
            else sheet.Cells = new Dictionary<long, string>(isUndo ? u.Before : u.After);
            if (u.FChanges != null) foreach (FChange x in u.FChanges) PutFmt(x.R, x.C, isUndo ? x.Old : x.New);
            if (u.FBefore != null) fmts = new Dictionary<long, CellFmt>(isUndo ? u.FBefore : u.FAfter);
            sheet.Invalidate();
            Touch();
        }
        void DoUndo()
        {
            TextBoxBase tb = ActiveText();
            if (tb != null) { tb.Undo(); return; }
            if (undo.Count == 0) { Msg(L.T("元に戻す操作はありません")); return; }
            UndoItem u = undo.Pop(); redo.Push(u); Revert(u, true);
        }
        void DoRedo()
        {
            if (ActiveText() != null) return;
            if (redo.Count == 0) { Msg(L.T("やり直す操作はありません")); return; }
            UndoItem u = redo.Pop(); undo.Push(u); Revert(u, false);
        }
        void Copy(bool cut)
        {
            TextBoxBase tb = ActiveText();
            if (tb != null) { if (cut) tb.Cut(); else tb.Copy(); return; }
            int r1, c1, r2, c2;
            if (!SelBounds(out r1, out c1, out r2, out c2)) return;
            // 列全体などの大きな選択は、データか書式のある範囲までに切り詰める (色だけ付けた空のセルも含める)
            int ur, uc; sheet.Used(out ur, out uc);
            foreach (long fk in fmts.Keys) { if (Sheet.KeyR(fk) > ur) ur = Sheet.KeyR(fk); if (Sheet.KeyC(fk) > uc) uc = Sheet.KeyC(fk); }
            r2 = Math.Min(r2, Math.Max(ur, r1)); c2 = Math.Min(c2, Math.Max(uc, c1));
            StringBuilder sb = new StringBuilder();
            string[,] raw = new string[r2 - r1 + 1, c2 - c1 + 1];
            CellFmt[,] cfm = new CellFmt[r2 - r1 + 1, c2 - c1 + 1];
            for (int r = r1; r <= r2; r++)
            {
                for (int c = c1; c <= c2; c++)
                {
                    raw[r - r1, c - c1] = sheet.Raw(r, c);
                    CellFmt cf0 = GetFmt(r, c); int eb = EffectiveBorder(r, c);
                    if (cf0 != null || eb != 0) { CellFmt cc = cf0 == null ? new CellFmt() : cf0.Clone(); cc.Bd = eb; cfm[r - r1, c - c1] = cc; }
                    if (c > c1) sb.Append('\t');
                    sb.Append(Csv.Quote(sheet.Display(r, c), '\t'));
                }
                sb.Append("\r\n");
            }
            string text = sb.ToString();
            try { Clipboard.SetText(text); }
            catch (Exception) { Msg(L.T("クリップボードを使用できませんでした")); return; }
            clipRaw = raw; clipFmt = cfm; clipR = r1; clipC = c1; clipText = text; clipCut = cut;
            if (cut)
            {
                // 切り取りは中身と一緒に書式も取り除く (貼り付け先へ移る)
                List<Change> ch = new List<Change>();
                foreach (KeyValuePair<long, string> kv in sheet.Cells)
                {
                    int r = Sheet.KeyR(kv.Key), c = Sheet.KeyC(kv.Key);
                    if (r >= r1 && r <= r2 && c >= c1 && c <= c2) AddChange(ch, r, c, null);
                }
                Dictionary<long, CellFmt> work = new Dictionary<long, CellFmt>();
                for (int r = r1; r <= r2; r++)
                    for (int c = c1; c <= c2; c++)
                    {
                        if (GetFmt(r, c) != null) work[Sheet.Key(r, c)] = new CellFmt();
                        foreach (int side in new int[] { CellFmt.T, CellFmt.Bo, CellFmt.L, CellFmt.R }) if ((EffectiveBorder(r, c) & side) != 0) SetEdge(work, r, c, side, false, false);
                    }
                Apply(ch, WorkToChanges(work));
            }
            Msg((r2 - r1 + 1) + L.T(" 行 × ") + (c2 - c1 + 1) + L.T(" 列を") + (cut ? L.T("切り取りました") : L.T("コピーしました")));
        }
        void Paste() { Paste(false); }
        void Paste(bool valuesOnly)
        {
            TextBoxBase tb = ActiveText();
            if (tb != null) { tb.Paste(); return; }
            string t;
            try { t = Clipboard.GetText(); } catch (Exception) { return; }
            if (string.IsNullOrEmpty(t)) return;
            int r1, c1, r2, c2;
            if (!SelBounds(out r1, out c1, out r2, out c2)) return;
            bool inner = !valuesOnly && clipText != null && SameClip(t, clipText);
            List<string[]> data = null;
            int h, w;
            if (inner) { h = clipRaw.GetLength(0); w = clipRaw.GetLength(1); }
            else
            {
                bool asCode = !valuesOnly && (plain || LooksLikeCode(t));
                if (asCode)
                {
                    // コードはカンマやタブで分けず、A 列に 1 行ずつ入れる
                    string pe; bool pn;
                    data = PlainLines(t, out pe, out pn);
                    c1 = c2 = 0; r2 = r1;
                }
                else data = Csv.Parse(t, '\t');
                h = data.Count; w = 0;
                foreach (string[] row in data) if (row.Length > w) w = row.Length;
                if (h == 0 || w == 0) return;
            }
            int sh = r2 - r1 + 1, sw = c2 - c1 + 1;
            int th = (sh > h && sh % h == 0) ? sh : h, tw = (sw > w && sw % w == 0) ? sw : w;
            List<Change> ch = new List<Change>();
            Dictionary<long, CellFmt> work = new Dictionary<long, CellFmt>();
            for (int i = 0; i < th; i++)
                for (int j = 0; j < tw; j++)
                {
                    string v;
                    if (inner)
                    {
                        v = clipRaw[i % h, j % w];
                        if (Sheet.IsFormula(v) && !clipCut) v = Refs.Shift(v, r1 + i - (clipR + i % h), c1 + j - (clipC + j % w));
                        if (InGrid(r1 + i, c1 + j))
                        {
                            // 色・文字飾り・フォントはそのまま置き換える。罫線は下の 2 回目のループで 4 辺ずつ引き直す
                            CellFmt src = clipFmt[i % h, j % w];
                            CellFmt n = src == null ? new CellFmt() : src.Clone();
                            n.Bd = 0;
                            work[Sheet.Key(r1 + i, c1 + j)] = n;
                        }
                    }
                    else { string[] row = data[i % h]; v = j % w < row.Length ? row[j % w] : ""; }
                    AddChange(ch, r1 + i, c1 + j, v);
                }
            if (inner)
            {
                for (int i = 0; i < th; i++)
                    for (int j = 0; j < tw; j++)
                    {
                        if (!InGrid(r1 + i, c1 + j)) continue;
                        CellFmt src = clipFmt[i % h, j % w];
                        int eb = src == null ? 0 : src.Bd;
                        foreach (int side in new int[] { CellFmt.T, CellFmt.Bo, CellFmt.L, CellFmt.R })
                            SetEdge(work, r1 + i, c1 + j, side, (eb & side) != 0, (eb & (side << 4)) != 0);
                    }
            }
            Apply(ch, WorkToChanges(work));
            Msg(th + L.T(" 行 × ") + tw + L.T(" 列を貼り付けました"));
        }
        void ClearRange(int r1, int c1, int r2, int c2)
        {
            List<Change> ch = new List<Change>();
            foreach (KeyValuePair<long, string> kv in sheet.Cells)
            {
                int r = Sheet.KeyR(kv.Key), c = Sheet.KeyC(kv.Key);
                if (r >= r1 && r <= r2 && c >= c1 && c <= c2) AddChange(ch, r, c, null);
            }
            Apply(ch);
        }
        void ClearSel()
        {
            TextBoxBase tb = ActiveText();
            if (tb != null) { tb.SelectedText = ""; return; }
            int r1, c1, r2, c2;
            if (SelBounds(out r1, out c1, out r2, out c2)) ClearRange(r1, c1, r2, c2);
        }
        void Fill(bool down)
        {
            if (ActiveText() != null) return;
            int r1, c1, r2, c2;
            if (!SelBounds(out r1, out c1, out r2, out c2)) return;
            List<Change> ch = new List<Change>();
            if (down)
            {
                int src = r1 == r2 ? r1 - 1 : r1, from = r1 == r2 ? r1 : r1 + 1;
                if (src < 0) return;
                for (int c = c1; c <= c2; c++)
                {
                    string raw = sheet.Raw(src, c);
                    for (int r = from; r <= r2; r++) AddChange(ch, r, c, Sheet.IsFormula(raw) ? Refs.Shift(raw, r - src, 0) : raw);
                }
            }
            else
            {
                int src = c1 == c2 ? c1 - 1 : c1, from = c1 == c2 ? c1 : c1 + 1;
                if (src < 0) return;
                for (int r = r1; r <= r2; r++)
                {
                    string raw = sheet.Raw(r, src);
                    for (int c = from; c <= c2; c++) AddChange(ch, r, c, Sheet.IsFormula(raw) ? Refs.Shift(raw, 0, c - src) : raw);
                }
            }
            Apply(ch);
        }
        void Structure(bool isRow, bool insert)
        {
            grid.EndEdit();
            int r1, c1, r2, c2;
            if (!SelBounds(out r1, out c1, out r2, out c2)) return;
            int at = isRow ? r1 : c1, cnt = isRow ? r2 - r1 + 1 : c2 - c1 + 1;
            StructureCore(isRow, at, insert ? cnt : -cnt);
            Msg(cnt + (isRow ? L.T(" 行を") : L.T(" 列を")) + (insert ? L.T("挿入しました") : L.T("削除しました")));
        }
        // n>0: at に n 行(列)挿入 / n<0: at から -n 行(列)削除
        internal void StructureCore(bool isRow, int at, int n)
        {
            if (recording && !macroRunning)
                recLines.Add((n > 0 ? "Insert" : "Delete") + (isRow ? "Rows(" : "Columns(") + (at + 1) + ", " + Math.Abs(n) + ")");
            Dictionary<long, string> after = new Dictionary<long, string>();
            foreach (KeyValuePair<long, string> kv in sheet.Cells)
            {
                int r = Sheet.KeyR(kv.Key), c = Sheet.KeyC(kv.Key), x = isRow ? r : c;
                if (n < 0) { if (x >= at && x < at - n) continue; if (x >= at - n) x += n; }
                else if (x >= at) x += n;
                if (isRow) r = x; else c = x;
                if (r >= rows || c >= cols) continue;
                string v = kv.Value;
                if (Sheet.IsFormula(v)) v = Refs.Restructure(v, isRow, at, n);
                after[Sheet.Key(r, c)] = v;
            }
            Dictionary<long, CellFmt> fafter = new Dictionary<long, CellFmt>();
            foreach (KeyValuePair<long, CellFmt> kv in fmts)
            {
                int r = Sheet.KeyR(kv.Key), c = Sheet.KeyC(kv.Key), x = isRow ? r : c;
                if (n < 0) { if (x >= at && x < at - n) continue; if (x >= at - n) x += n; }
                else if (x >= at) x += n;
                if (isRow) r = x; else c = x;
                if (r >= rows || c >= cols) continue;
                fafter[Sheet.Key(r, c)] = kv.Value;
            }
            if (!macroRunning)
            {
                UndoItem u = new UndoItem(); u.Before = sheet.Cells; u.After = new Dictionary<long, string>(after); u.FBefore = fmts; u.FAfter = new Dictionary<long, CellFmt>(fafter);
                undo.Push(u); redo.Clear();
            }
            sheet.Cells = after; fmts = fafter; sheet.Invalidate();
            if (!macroRunning) Touch();
        }
        static int SortCmp(object a, object b, bool asc)
        {
            if (a is string && (string)a == "") a = null;
            if (b is string && (string)b == "") b = null;
            if (a == null || b == null) return a == null ? (b == null ? 0 : 1) : -1;
            int c = Parser.Compare(a, b);
            return asc ? c : -c;
        }
        void SortRows(bool asc)
        {
            grid.EndEdit();
            int r1, c1, r2, c2;
            if (!SelBounds(out r1, out c1, out r2, out c2)) return;
            int keyC = grid.CurrentCell.ColumnIndex;
            if (r1 == r2)
            {
                int ur, uc; sheet.Used(out ur, out uc);
                r1 = miHeader.Checked ? 1 : 0; r2 = ur; c1 = 0; c2 = uc;
            }
            if (r2 <= r1) { Msg(L.T("並べ替えるデータがありません")); return; }
            int top = r1;
            object[] keys = new object[r2 - r1 + 1];
            List<int> order = new List<int>();
            for (int r = r1; r <= r2; r++) { keys[r - r1] = sheet.Eval(r, keyC); order.Add(r); }
            order.Sort(delegate(int a, int b) { int x = SortCmp(keys[a - top], keys[b - top], asc); return x != 0 ? x : a.CompareTo(b); });
            List<Change> ch = new List<Change>();
            List<FChange> fch = new List<FChange>();
            for (int i = 0; i < order.Count; i++)
            {
                if (order[i] == r1 + i) continue;
                for (int c = c1; c <= c2; c++)
                {
                    AddChange(ch, r1 + i, c, sheet.Raw(order[i], c));
                    FChange fx = new FChange(); fx.R = r1 + i; fx.C = c; fx.Old = GetFmt(r1 + i, c); fx.New = GetFmt(order[i], c);
                    fch.Add(fx);
                }
            }
            Apply(ch, fch);
            Msg(Sheet.ColName(keyC) + L.T(" 列で") + (asc ? L.T("昇順") : L.T("降順")) + L.T("に並べ替えました (") + (r1 + 1) + L.T("～") + (r2 + 1) + L.T(" 行)"));
        }

        // ---- 行数の上限と列数
        string SettingsPath { get { return Path.Combine(Path.GetDirectoryName(Application.ExecutablePath), "YuuriEditor.settings.txt"); } }
        void LoadSettings()
        {
            try
            {
                if (!File.Exists(SettingsPath)) return;
                foreach (string line in File.ReadAllLines(SettingsPath))
                {
                    string[] kv = line.Split('=');
                    if (kv.Length == 2 && kv[0].Trim() == "lang") { string lv = kv[1].Trim(); if (lv == "en" || lv == "ja") langSetting = lv; continue; }
                    int v;
                    if (kv.Length != 2 || !int.TryParse(kv[1].Trim(), out v)) continue;
                    string k = kv[0].Trim();
                    if (k == "grid") { showGrid = v != 0; continue; }
                    if (v < 1) continue;
                    if (k == "rows") defRows = Math.Min(v, MaxRows); else if (k == "cols") defCols = Math.Min(v, MaxCols);
                    else if (k == "dark") dark = v == 1;
                    else if (k == "grid") showGrid = v == 1;
                }
            }
            catch (Exception) { }
        }
        void SaveSettings()
        {
            try { File.WriteAllText(SettingsPath, "rows=" + defRows + "\r\ncols=" + defCols + "\r\n" + (dark ? "dark=1\r\n" : "") + (showGrid ? "" : "grid=0\r\n") + (langSetting != null ? "lang=" + langSetting + "\r\n" : "")); }
            catch (Exception ex) { Msg(L.T("設定を保存できませんでした: ") + ex.Message); }
        }
        bool AskOverLimit(string file, int need)
        {
            if (testMode) return false;
            return MessageBox.Show(this,
                Path.GetFileName(file) + L.T(" は ") + need.ToString("N0") + L.T(" 行あり、設定されている上限の ") + defRows.ToString("N0") + L.T(" 行を超えています。\n\n") +
                L.T("今回だけ上限を超えて開きますか?\n(上限は 行と列 → 行数の上限と列数の設定 で変更できます)"),
                App, MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes;
        }
        void GrowCols(int n)
        {
            grid.EndEdit();
            if (cols + n > MaxCols) { Msg(L.T("列はこれ以上増やせません (最大 ") + MaxCols.ToString("N0") + L.T(" 列)")); return; }
            cols += n;
            BuildGrid();
            Msg(L.T("シートの大きさ: ") + rows.ToString("N0") + L.T(" 行 × ") + cols.ToString("N0") + L.T(" 列"));
        }
        // 問題があればその説明を返す。成功なら null
        internal string ApplySize(int r, int c, bool save)
        {
            if (r < 1 || r > MaxRows) return L.T("行数の上限は 1 ～ ") + MaxRows.ToString("N0") + L.T(" で指定してください。");
            if (c < 1 || c > MaxCols) return L.T("列数は 1 ～ ") + MaxCols.ToString("N0") + L.T(" で指定してください。");
            int ur, uc; sheet.Used(out ur, out uc);
            if (r <= ur || c <= uc) return L.T("データが入っている範囲 (") + (ur + 1).ToString("N0") + L.T(" 行 × ") + (uc + 1).ToString("N0") + L.T(" 列) より小さくはできません。");
            grid.EndEdit();
            bigSel = false;
            rows = r; cols = c; defRows = r; defCols = c;
            BuildGrid();
            if (save) SaveSettings();
            Msg(L.T("シートの大きさ: ") + rows.ToString("N0") + L.T(" 行 × ") + cols.ToString("N0") + L.T(" 列"));
            return null;
        }
        void ShowSizeDialog()
        {
            grid.EndEdit();
            using (Form d = new Form())
            {
                d.Text = L.T("行数の上限と列数の設定"); d.Font = Font; d.FormBorderStyle = FormBorderStyle.FixedDialog; d.MinimizeBox = false; d.MaximizeBox = false;
                d.StartPosition = FormStartPosition.CenterParent; d.ShowInTaskbar = false; d.AutoSize = true; d.AutoSizeMode = AutoSizeMode.GrowAndShrink;
                TableLayoutPanel t = new TableLayoutPanel();
                t.ColumnCount = 2; t.AutoSize = true; t.AutoSizeMode = AutoSizeMode.GrowAndShrink; t.Padding = new Padding(10); t.Dock = DockStyle.Fill;
                NumericUpDown nr = new NumericUpDown(), nc = new NumericUpDown();
                NumericUpDown[] all = { nr, nc };
                string[] names = { L.T("行数の上限 (縦)"), L.T("列数 (横)") };
                decimal[] maxs = { MaxRows, MaxCols };
                decimal[] vals = { rows, cols };
                for (int i = 0; i < 2; i++)
                {
                    all[i].Minimum = 1; all[i].Maximum = maxs[i]; all[i].Value = Math.Min(maxs[i], vals[i]);
                    all[i].ThousandsSeparator = true; all[i].Width = (int)(150 * scale); all[i].TextAlign = HorizontalAlignment.Right;
                    all[i].Increment = i == 0 ? 10000 : 10;
                    Label l = new Label(); l.Text = names[i]; l.AutoSize = true; l.Anchor = AnchorStyles.Left; l.Margin = new Padding(3, 6, 12, 6);
                    t.Controls.Add(l, 0, i); t.Controls.Add(all[i], 1, i);
                }
                Label note = new Label(); note.AutoSize = true; note.ForeColor = Color.Gray; note.Margin = new Padding(3, 8, 3, 8);
                note.Text = L.T("既定は 65,536 行 × 256 列 (A～IV) です。\n行は最大 ") + MaxRows.ToString("N0") + L.T("、列は最大 ") + MaxCols.ToString("N0") + L.T(" まで指定できます。\nこの設定は保存され、次回からの新規シートにも使われます。");
                t.Controls.Add(note, 0, 2); t.SetColumnSpan(note, 2);
                FlowLayoutPanel fl = new FlowLayoutPanel(); fl.AutoSize = true; fl.FlowDirection = FlowDirection.RightToLeft; fl.Dock = DockStyle.Fill;
                Button bc = new Button(); bc.Text = L.T("キャンセル"); bc.AutoSize = true; bc.DialogResult = DialogResult.Cancel;
                Button bo = new Button(); bo.Text = "OK"; bo.AutoSize = true; bo.DialogResult = DialogResult.OK;
                Button bd = new Button(); bd.Text = L.T("既定値に戻す"); bd.AutoSize = true;
                bd.Click += delegate { nr.Value = 65536; nc.Value = 256; };
                fl.Controls.Add(bc); fl.Controls.Add(bo); fl.Controls.Add(bd);
                t.Controls.Add(fl, 0, 3); t.SetColumnSpan(fl, 2);
                d.Controls.Add(t);
                d.AcceptButton = bo; d.CancelButton = bc;
                while (d.ShowDialog(this) == DialogResult.OK)
                {
                    string err = ApplySize((int)nr.Value, (int)nc.Value, true);
                    if (err == null) break;
                    MessageBox.Show(this, err, App, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }

        // ---- Excel ブック (.xlsx) の書き出しと読み込み
        static bool IsXlsx(string f) { string e = Path.GetExtension(f ?? "").ToLowerInvariant(); return e == ".xlsx" || e == ".xlsm"; }
        static string XmlEsc(string s)
        {
            StringBuilder sb = new StringBuilder(s.Length + 8);
            foreach (char ch in s)
            {
                if (ch == '&') sb.Append("&amp;");
                else if (ch == '<') sb.Append("&lt;");
                else if (ch == '>') sb.Append("&gt;");
                else if (ch == '"') sb.Append("&quot;");
                else if ((ch < 0x20 && ch != '\t' && ch != '\n' && ch != '\r') || ch == '￾' || ch == '￿') continue;
                else sb.Append(ch);
            }
            return sb.ToString();
        }
        static readonly HashSet<string> XlErrors = new HashSet<string>(new string[] { "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A" });
        static readonly Regex XlfnRx = new Regex(@"(?<![\w.])CONCAT\(", RegexOptions.IgnoreCase);
        // Excel では省略できない引数を補う: ROUND(x) → ROUND(x,0) など (ゆうりちゃんエディタでは省略できる)
        static string ToExcelFormula(string f)
        {
            StringBuilder sb = new StringBuilder();
            Stack<int[]> calls = new Stack<int[]>();   // {必要な引数の数 (0=補わない), 今までのカンマの数}
            int i = 0, n = f.Length;
            while (i < n)
            {
                char ch = f[i];
                if (ch == '"')
                {
                    int j = i + 1;
                    while (j < n) { if (f[j] == '"') { if (j + 1 < n && f[j + 1] == '"') j += 2; else break; } else j++; }
                    j = Math.Min(n, j + 1);
                    sb.Append(f, i, j - i); i = j; continue;
                }
                if (char.IsLetter(ch) || ch == '_')
                {
                    int j = i;
                    while (j < n && (char.IsLetterOrDigit(f[j]) || f[j] == '_' || f[j] == '.' || f[j] == '$')) j++;
                    string name = f.Substring(i, j - i);
                    if (j < n && f[j] == '(' && name.Equals("CONCAT", StringComparison.OrdinalIgnoreCase))
                    {
                        // 範囲を使わない CONCAT は、古い Excel でも使える CONCATENATE にする
                        int depth = 0, k = j; bool range = false, q = false;
                        for (; k < n; k++)
                        {
                            char x = f[k];
                            if (x == '"') q = !q;
                            else if (!q && x == '(') depth++;
                            else if (!q && x == ')') { if (--depth == 0) break; }
                            else if (!q && x == ':') range = true;
                        }
                        name = range ? "_xlfn.CONCAT" : "CONCATENATE";
                    }
                    sb.Append(name); i = j;
                    if (i < n && f[i] == '(')
                    {
                        string u = name.ToUpperInvariant();
                        calls.Push(new int[] { u == "ROUND" || u == "ROUNDUP" || u == "ROUNDDOWN" ? 2 : 0, 0 });
                        sb.Append('('); i++;
                    }
                    continue;
                }
                if (ch == '(') { calls.Push(new int[] { 0, 0 }); sb.Append(ch); i++; continue; }
                if (ch == ',' && calls.Count > 0) { calls.Peek()[1]++; sb.Append(ch); i++; continue; }
                if (ch == ')' && calls.Count > 0)
                {
                    int[] c = calls.Pop();
                    if (c[0] == 2 && c[1] == 0) sb.Append(",0");
                    sb.Append(ch); i++; continue;
                }
                sb.Append(ch); i++;
            }
            return sb.ToString();
        }
        static string Hex6(int argb) { return "FF" + (argb & 0xFFFFFF).ToString("X6"); }
        static void ZipText(ZipArchive z, string name, string text)
        {
            ZipArchiveEntry e = z.CreateEntry(name, CompressionLevel.Optimal);
            using (StreamWriter w = new StreamWriter(e.Open(), new UTF8Encoding(false))) w.Write(text);
        }
        internal void SaveXlsx(string file)
        {
            CultureInfo inv = CultureInfo.InvariantCulture;
            // 書き出すセル: 値・書式のあるセルと、上や左の罫線を隣から受け取るセル
            HashSet<long> keys = new HashSet<long>(sheet.Cells.Keys);
            foreach (KeyValuePair<long, CellFmt> kv in fmts)
            {
                keys.Add(kv.Key);
                int r = Sheet.KeyR(kv.Key), c = Sheet.KeyC(kv.Key);
                if ((kv.Value.Bd & CellFmt.Bo) != 0) keys.Add(Sheet.Key(r + 1, c));
                if ((kv.Value.Bd & CellFmt.R) != 0) keys.Add(Sheet.Key(r, c + 1));
            }
            List<long> order = new List<long>(keys);
            order.Sort();

            List<string> fonts = new List<string>(), fills = new List<string>(), borders = new List<string>(), xfs = new List<string>();
            Dictionary<string, int> fontIx = new Dictionary<string, int>(), fillIx = new Dictionary<string, int>(), borderIx = new Dictionary<string, int>(), xfIx = new Dictionary<string, int>();
            Func<bool, bool, bool, int, string, float, string> fontXml = delegate(bool bo, bool it, bool un, int fg, string fn, float sz)
            {
                return "<font>" + (bo ? "<b/>" : "") + (it ? "<i/>" : "") + (un ? "<u/>" : "") + "<sz val=\"" + (sz > 0 ? sz : DefSize).ToString(inv) + "\"/>" +
                    (fg != 0 ? "<color rgb=\"" + Hex6(fg) + "\"/>" : "") + "<name val=\"" + XmlEsc(fn ?? DefFont) + "\"/><family val=\"3\"/><charset val=\"128\"/></font>";
            };
            fonts.Add(fontXml(false, false, false, 0, null, 0)); fontIx[fonts[0]] = 0;
            fills.Add("<fill><patternFill patternType=\"none\"/></fill>"); fills.Add("<fill><patternFill patternType=\"gray125\"/></fill>");
            borders.Add("<border><left/><right/><top/><bottom/><diagonal/></border>"); borderIx[borders[0]] = 0;
            xfs.Add("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>"); xfIx["0|0|0|0"] = 0;
            Func<string, List<string>, Dictionary<string, int>, int> intern = delegate(string x, List<string> list, Dictionary<string, int> ix)
            {
                int i;
                if (!ix.TryGetValue(x, out i)) { i = list.Count; list.Add(x); ix[x] = i; }
                return i;
            };

            int maxR = 0, maxC = 0;
            string tmp = file + ".yuuri-tmp";
            using (FileStream fs = new FileStream(tmp, FileMode.Create, FileAccess.Write))
            using (ZipArchive z = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                ZipArchiveEntry se = z.CreateEntry("xl/worksheets/sheet1.xml", CompressionLevel.Optimal);
                using (StreamWriter w = new StreamWriter(se.Open(), new UTF8Encoding(false)))
                {
                    w.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
                    bool frozen = miFreeze != null && miFreeze.Checked;
                    w.Write("<sheetViews><sheetView workbookViewId=\"0\"" + (showGrid ? "" : " showGridLines=\"0\"") + (zoom != 100 ? " zoomScale=\"" + zoom + "\"" : "") + ">");
                    if (frozen) w.Write("<pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\"/>");
                    w.Write("</sheetView></sheetViews>");
                    double unit = scale * zoom / 100.0;
                    int defPx = (int)Math.Round(88 * unit);
                    w.Write("<sheetFormatPr defaultColWidth=\"" + Math.Round((88 - 5) / 7.0, 2).ToString(inv) + "\" defaultRowHeight=\"16.5\"/>");
                    StringBuilder colsXml = new StringBuilder();
                    for (int c = 0; c < grid.ColumnCount; c++)
                    {
                        int px = grid.Columns[c].Width;
                        if (Math.Abs(px - defPx) <= 1) continue;
                        double wd = Math.Max(0.5, Math.Round((px / unit - 5) / 7.0, 2));
                        colsXml.Append("<col min=\"" + (c + 1) + "\" max=\"" + (c + 1) + "\" width=\"" + wd.ToString(inv) + "\" customWidth=\"1\"/>");
                    }
                    if (colsXml.Length > 0) w.Write("<cols>" + colsXml + "</cols>");
                    w.Write("<sheetData>");
                    int curRow = -1;
                    foreach (long key in order)
                    {
                        int r = Sheet.KeyR(key), c = Sheet.KeyC(key);
                        if (r >= MaxRows || c >= 16384) continue;
                        string raw = sheet.Raw(r, c);
                        CellFmt cf = GetFmt(r, c);
                        int eb = EffectiveBorder(r, c);
                        // 値の種類
                        int numFmt = 0; string cell = null, tAttr = null;
                        double d; bool pc;
                        if (raw == null) { }
                        else if (Sheet.IsFormula(raw))
                        {
                            object v = sheet.Eval(r, c);
                            string fx = ToExcelFormula(raw.Substring(1));
                            string vx = "";
                            if (v is double) vx = "<v>" + ((double)v).ToString("R", inv) + "</v>";
                            else if (v is bool) { tAttr = "b"; vx = "<v>" + ((bool)v ? "1" : "0") + "</v>"; }
                            else if (v is Err) { if (XlErrors.Contains(v.ToString())) { tAttr = "e"; vx = "<v>" + XmlEsc(v.ToString()) + "</v>"; } }
                            else if (v != null) { tAttr = "str"; vx = "<v>" + XmlEsc(Sheet.Fmt(v)) + "</v>"; }
                            cell = "<f>" + XmlEsc(fx) + "</f>" + vx;
                        }
                        else if (raw[0] != '\'' && FillSeries.IsPlainNumber(raw, out d, out pc))
                        {
                            if (pc) { d /= 100; numFmt = Math.Round(d * 100) == d * 100 ? 9 : 10; }
                            cell = "<v>" + d.ToString("R", inv) + "</v>";
                        }
                        else if (raw.Equals("TRUE", StringComparison.OrdinalIgnoreCase) || raw.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
                        { tAttr = "b"; cell = "<v>" + (raw.Equals("TRUE", StringComparison.OrdinalIgnoreCase) ? "1" : "0") + "</v>"; }
                        else
                        {
                            string text = raw[0] == '\'' ? raw.Substring(1) : raw;
                            tAttr = "inlineStr"; cell = "<is><t xml:space=\"preserve\">" + XmlEsc(text) + "</t></is>";
                        }
                        // 書式
                        int fontId = 0, fillId = 0, borderId = 0;
                        if (cf != null)
                        {
                            if (cf.B || cf.I || cf.U || cf.Fg != 0 || cf.Fn != null || cf.Sz > 0) fontId = intern(fontXml(cf.B, cf.I, cf.U, cf.Fg, cf.Fn, cf.Sz), fonts, fontIx);
                            if (cf.Bg != 0) fillId = intern("<fill><patternFill patternType=\"solid\"><fgColor rgb=\"" + Hex6(cf.Bg) + "\"/><bgColor indexed=\"64\"/></patternFill></fill>", fills, fillIx);
                        }
                        if (eb != 0)
                        {
                            Func<int, string, string> side = delegate(int bit, string nm)
                            {
                                if ((eb & bit) == 0) return "<" + nm + "/>";
                                return "<" + nm + " style=\"" + ((eb & (bit << 4)) != 0 ? "medium" : "thin") + "\"><color rgb=\"FF000000\"/></" + nm + ">";
                            };
                            borderId = intern("<border>" + side(CellFmt.L, "left") + side(CellFmt.R, "right") + side(CellFmt.T, "top") + side(CellFmt.Bo, "bottom") + "<diagonal/></border>", borders, borderIx);
                        }
                        if (fillId == 1) fillId = 0;
                        int style = 0;
                        if (fontId != 0 || fillId != 0 || borderId != 0 || numFmt != 0)
                        {
                            string k = numFmt + "|" + fontId + "|" + fillId + "|" + borderId;
                            if (!xfIx.TryGetValue(k, out style))
                            {
                                style = xfs.Count; xfIx[k] = style;
                                xfs.Add("<xf numFmtId=\"" + numFmt + "\" fontId=\"" + fontId + "\" fillId=\"" + fillId + "\" borderId=\"" + borderId + "\" xfId=\"0\"" +
                                    (numFmt != 0 ? " applyNumberFormat=\"1\"" : "") + (fontId != 0 ? " applyFont=\"1\"" : "") + (fillId != 0 ? " applyFill=\"1\"" : "") + (borderId != 0 ? " applyBorder=\"1\"" : "") + "/>");
                            }
                        }
                        if (cell == null && style == 0) continue;
                        if (r != curRow)
                        {
                            if (curRow >= 0) w.Write("</row>");
                            curRow = r;
                            int th; string ht = "";
                            if (rowTall.TryGetValue(r, out th)) ht = " ht=\"" + Math.Round(th / unit * 0.75, 2).ToString(inv) + "\" customHeight=\"1\"";
                            w.Write("<row r=\"" + (r + 1) + "\"" + ht + ">");
                        }
                        if (r > maxR) maxR = r;
                        if (c > maxC) maxC = c;
                        w.Write("<c r=\"" + Sheet.ColName(c) + (r + 1) + "\"" + (style != 0 ? " s=\"" + style + "\"" : "") + (tAttr != null ? " t=\"" + tAttr + "\"" : "") +
                            (cell == null ? "/>" : ">" + cell + "</c>"));
                    }
                    if (curRow >= 0) w.Write("</row>");
                    w.Write("</sheetData></worksheet>");
                }
                // 罫線の数え直し (fills の 0,1 は既定の 2 つ)
                ZipText(z, "xl/styles.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                    "<fonts count=\"" + fonts.Count + "\">" + string.Join("", fonts.ToArray()) + "</fonts>" +
                    "<fills count=\"" + fills.Count + "\">" + string.Join("", fills.ToArray()) + "</fills>" +
                    "<borders count=\"" + borders.Count + "\">" + string.Join("", borders.ToArray()) + "</borders>" +
                    "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                    "<cellXfs count=\"" + xfs.Count + "\">" + string.Join("", xfs.ToArray()) + "</cellXfs>" +
                    "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>");
                ZipText(z, "xl/workbook.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                    "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets><calcPr calcId=\"0\" fullCalcOnLoad=\"1\"/></workbook>");
                ZipText(z, "xl/_rels/workbook.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                    "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>");
                ZipText(z, "_rels/.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
                ZipText(z, "[Content_Types].xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                    "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                    "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                    "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                    "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/></Types>");
            }
            File.Copy(tmp, file, true);
            File.Delete(tmp);
        }

        static XmlDocument ZipXml(ZipArchive z, string name)
        {
            ZipArchiveEntry e = z.GetEntry(name);
            if (e == null) foreach (ZipArchiveEntry x in z.Entries) if (string.Equals(x.FullName, name, StringComparison.OrdinalIgnoreCase)) { e = x; break; }
            if (e == null) return null;
            XmlDocument d = new XmlDocument();
            d.XmlResolver = null;
            using (Stream st = e.Open()) d.Load(st);
            return d;
        }
        static XmlNodeList Nodes(XmlNode n, string path) { return n.SelectNodes(path); }
        static string Attr(XmlNode n, string name) { if (n == null || n.Attributes == null) return null; XmlAttribute a = n.Attributes[name]; return a == null ? null : a.Value; }
        static XmlNode Child(XmlNode n, string local) { if (n == null) return null; foreach (XmlNode c in n.ChildNodes) if (c.LocalName == local) return c; return null; }
        static int ParseArgb(string s) { int v; return s != null && s.Length >= 6 && int.TryParse(s.Substring(s.Length - 6), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out v) ? v | unchecked((int)0xFF000000) : 0; }
        static bool IsDateFormat(int id, string code)
        {
            if ((id >= 14 && id <= 22) || (id >= 27 && id <= 36) || (id >= 45 && id <= 47) || (id >= 50 && id <= 58)) return true;
            if (code == null) return false;
            string c = Regex.Replace(code, "\"[^\"]*\"|\\[[^\\]]*\\]|\\\\.", "").ToLowerInvariant();
            return c.IndexOf('y') >= 0 || c.IndexOf('d') >= 0 || (c.IndexOf('m') >= 0 && c.IndexOf('h') < 0 && c.IndexOf('s') < 0) || c.IndexOf('h') >= 0;
        }
        class XlStyle { public CellFmt F; public int Bd; public bool Date, Pct; }
        // 最初のシートを読み込む。返り値: 最大の行と列 (0 始まり)
        internal void LoadXlsx(string file, out Dictionary<long, string> cells, out Dictionary<long, CellFmt> fm, out Dictionary<int, double> widths, out int maxR, out int maxC)
        {
            CultureInfo inv = CultureInfo.InvariantCulture;
            cells = new Dictionary<long, string>(); fm = new Dictionary<long, CellFmt>(); widths = new Dictionary<int, double>();
            maxR = -1; maxC = -1;
            using (FileStream fs = File.OpenRead(file))
            using (ZipArchive z = new ZipArchive(fs, ZipArchiveMode.Read))
            {
                // 最初のシートの場所
                string sheetPath = "xl/worksheets/sheet1.xml";
                XmlDocument wb = ZipXml(z, "xl/workbook.xml"), rels = ZipXml(z, "xl/_rels/workbook.xml.rels");
                if (wb != null && rels != null)
                {
                    XmlNode sh = wb.SelectSingleNode("//*[local-name()='sheets']/*[local-name()='sheet']");
                    string rid = null;
                    if (sh != null) foreach (XmlAttribute a in sh.Attributes) if (a.LocalName == "id") rid = a.Value;
                    foreach (XmlNode rel in Nodes(rels, "//*[local-name()='Relationship']"))
                        if (Attr(rel, "Id") == rid)
                        {
                            string t = Attr(rel, "Target").Replace('\\', '/');
                            sheetPath = t.StartsWith("/", StringComparison.Ordinal) ? t.Substring(1) : "xl/" + t;
                        }
                }
                // 共有文字列 (ふりがな rPh は除く)
                List<string> ss = new List<string>();
                XmlDocument sst = ZipXml(z, "xl/sharedStrings.xml");
                if (sst != null)
                    foreach (XmlNode si in Nodes(sst, "//*[local-name()='si']"))
                    {
                        StringBuilder sb = new StringBuilder();
                        foreach (XmlNode t in si.SelectNodes(".//*[local-name()='t'][not(ancestor::*[local-name()='rPh'])]")) sb.Append(t.InnerText);
                        ss.Add(sb.ToString());
                    }
                // スタイル
                List<XlStyle> styles = new List<XlStyle>();
                XmlDocument st = ZipXml(z, "xl/styles.xml");
                if (st != null)
                {
                    Dictionary<int, string> codes = new Dictionary<int, string>();
                    foreach (XmlNode nf in Nodes(st, "//*[local-name()='numFmts']/*[local-name()='numFmt']"))
                    { int id; if (int.TryParse(Attr(nf, "numFmtId"), out id)) codes[id] = Attr(nf, "formatCode"); }
                    List<XmlNode> fontN = new List<XmlNode>(), fillN = new List<XmlNode>(), borderN = new List<XmlNode>();
                    foreach (XmlNode x in Nodes(st, "//*[local-name()='fonts']/*[local-name()='font']")) fontN.Add(x);
                    foreach (XmlNode x in Nodes(st, "//*[local-name()='fills']/*[local-name()='fill']")) fillN.Add(x);
                    foreach (XmlNode x in Nodes(st, "//*[local-name()='borders']/*[local-name()='border']")) borderN.Add(x);
                    Func<XmlNode, string, string> val = delegate(XmlNode n, string child) { return Attr(Child(n, child), "val"); };
                    string defName = fontN.Count > 0 ? val(fontN[0], "name") : null;
                    string defSz = fontN.Count > 0 ? val(fontN[0], "sz") : null;
                    foreach (XmlNode xf in Nodes(st, "//*[local-name()='cellXfs']/*[local-name()='xf']"))
                    {
                        XlStyle xs = new XlStyle(); CellFmt f = new CellFmt();
                        int fid, flid, bid, nid;
                        int.TryParse(Attr(xf, "fontId"), out fid); int.TryParse(Attr(xf, "fillId"), out flid);
                        int.TryParse(Attr(xf, "borderId"), out bid); int.TryParse(Attr(xf, "numFmtId"), out nid);
                        if (fid > 0 && fid < fontN.Count)
                        {
                            XmlNode fo = fontN[fid];
                            Func<string, bool> on = delegate(string nm) { XmlNode c = Child(fo, nm); if (c == null) return false; string v = Attr(c, "val"); return v == null || (v != "0" && v != "false" && v != "none"); };
                            f.B = on("b"); f.I = on("i"); f.U = on("u");
                            f.Fg = ParseArgb(Attr(Child(fo, "color"), "rgb"));
                            if ((f.Fg & 0xFFFFFF) == 0) f.Fg = 0;
                            string nm2 = val(fo, "name"), sz = val(fo, "sz");
                            if (nm2 != null && nm2 != defName) f.Fn = nm2;
                            float szv;
                            if (sz != null && sz != defSz && float.TryParse(sz, NumberStyles.Float, inv, out szv)) f.Sz = szv;
                        }
                        if (flid > 1 && flid < fillN.Count)
                        {
                            XmlNode pf = Child(fillN[flid], "patternFill");
                            if (pf != null && Attr(pf, "patternType") == "solid") f.Bg = ParseArgb(Attr(Child(pf, "fgColor"), "rgb"));
                        }
                        if (bid > 0 && bid < borderN.Count)
                        {
                            string[] names = { "top", "bottom", "left", "right" };
                            int[] bits = { CellFmt.T, CellFmt.Bo, CellFmt.L, CellFmt.R };
                            for (int i = 0; i < 4; i++)
                            {
                                string sty = Attr(Child(borderN[bid], names[i]), "style");
                                if (string.IsNullOrEmpty(sty) || sty == "none") continue;
                                xs.Bd |= bits[i];
                                if (sty == "medium" || sty == "thick" || sty == "double" || sty.StartsWith("medium", StringComparison.Ordinal)) xs.Bd |= bits[i] << 4;
                            }
                        }
                        string code; codes.TryGetValue(nid, out code);
                        xs.Date = IsDateFormat(nid, code);
                        xs.Pct = nid == 9 || nid == 10 || (code != null && code.EndsWith("%", StringComparison.Ordinal));
                        xs.F = f.IsEmpty ? null : f;
                        styles.Add(xs);
                    }
                }
                Dictionary<long, CellFmt> fmd = fm;
                Func<int, int, CellFmt> at = delegate(int r, int c)
                {
                    CellFmt f; long k = Sheet.Key(r, c);
                    if (!fmd.TryGetValue(k, out f)) { f = new CellFmt(); fmd[k] = f; }
                    return f;
                };
                // シート本体 (大きいので順に読む)
                ZipArchiveEntry se = z.GetEntry(sheetPath);
                if (se == null) throw new InvalidDataException(L.T("シートが見つかりません: ") + sheetPath);
                Dictionary<string, string> shared = new Dictionary<string, string>();
                Dictionary<string, int[]> sharedAt = new Dictionary<string, int[]>();
                XmlReaderSettings xs2 = new XmlReaderSettings(); xs2.DtdProcessing = DtdProcessing.Prohibit; xs2.XmlResolver = null;
                using (Stream ses = se.Open())
                using (XmlReader x = XmlReader.Create(ses, xs2))
                {
                    int row = -1, col = -1;
                    while (x.Read())
                    {
                        if (x.NodeType != XmlNodeType.Element) continue;
                        if (x.LocalName == "col")
                        {
                            int a, b; double wd;
                            if (int.TryParse(x.GetAttribute("min"), out a) && int.TryParse(x.GetAttribute("max"), out b) && double.TryParse(x.GetAttribute("width"), NumberStyles.Float, inv, out wd))
                                for (int c = a - 1; c < Math.Min(b, MaxCols); c++) widths[c] = wd;
                        }
                        else if (x.LocalName == "row")
                        {
                            int rr; row = int.TryParse(x.GetAttribute("r"), out rr) ? rr - 1 : row + 1; col = -1;
                        }
                        else if (x.LocalName == "c")
                        {
                            string refA = x.GetAttribute("r"), sA = x.GetAttribute("s"), tA = x.GetAttribute("t");
                            int r = row, c = col + 1; bool ar, ac;
                            if (refA != null) Refs.TryParse(refA, out r, out c, out ar, out ac);
                            col = c;
                            string f = null, fT = null, fSi = null, v = null; StringBuilder inl = null;
                            if (!x.IsEmptyElement)
                            {
                                using (XmlReader sub = x.ReadSubtree())
                                {
                                    sub.Read();
                                    sub.Read();
                                    while (!sub.EOF)
                                    {
                                        if (sub.NodeType == XmlNodeType.Element)
                                        {
                                            string nm = sub.LocalName;
                                            if (nm == "f") { fT = sub.GetAttribute("t"); fSi = sub.GetAttribute("si"); f = sub.ReadElementContentAsString(); continue; }
                                            if (nm == "v") { v = sub.ReadElementContentAsString(); continue; }
                                            if (nm == "rPh") { sub.Skip(); continue; }
                                            if (nm == "t") { if (inl == null) inl = new StringBuilder(); inl.Append(sub.ReadElementContentAsString()); continue; }
                                        }
                                        sub.Read();
                                    }
                                }
                            }
                            if (r < 0 || c < 0 || c >= MaxCols || r >= MaxRows) continue;
                            int si2; XlStyle sty = int.TryParse(sA, out si2) && si2 > 0 && si2 < styles.Count ? styles[si2] : null;
                            string raw = null;
                            if (f != null && fT == "shared" && fSi != null)
                            {
                                if (f.Length > 0) { shared[fSi] = f; sharedAt[fSi] = new int[] { r, c }; }
                                else if (shared.ContainsKey(fSi)) f = Refs.Shift(shared[fSi], r - sharedAt[fSi][0], c - sharedAt[fSi][1]);
                            }
                            if (f != null && f.Length > 0) raw = "=" + f.Replace("_xlfn.", "").Replace("_xlws.", "");
                            else if (tA == "s") { int ix; if (int.TryParse(v, out ix) && ix >= 0 && ix < ss.Count) raw = ss[ix]; }
                            else if (tA == "inlineStr") raw = inl == null ? null : inl.ToString();
                            else if (tA == "str" || tA == "e") raw = v;
                            else if (tA == "b") raw = v == "1" ? "TRUE" : "FALSE";
                            else if (v != null)
                            {
                                double d;
                                if (double.TryParse(v, NumberStyles.Float, inv, out d))
                                {
                                    if (sty != null && sty.Date && d >= 0 && d < 2958466)
                                    {
                                        DateTime dt = DateTime.FromOADate(d);
                                        raw = d < 1 ? dt.ToString("H:mm:ss", inv) : dt.TimeOfDay.Ticks == 0 ? dt.ToString("yyyy/MM/dd", inv) : dt.ToString("yyyy/MM/dd HH:mm:ss", inv);
                                    }
                                    else if (sty != null && sty.Pct) raw = Sheet.FormatNum(Math.Round(d * 100, 10)) + "%";
                                    else raw = Sheet.FormatNum(d);
                                }
                                else raw = v;
                            }
                            if (raw != null && raw.Length > 0 && !(f != null && f.Length > 0) && (raw[0] == '=' || raw[0] == '\'')) raw = "'" + raw;
                            if (!string.IsNullOrEmpty(raw)) cells[Sheet.Key(r, c)] = raw;
                            if (sty != null && (sty.F != null || sty.Bd != 0))
                            {
                                CellFmt cf = at(r, c);
                                if (sty.F != null) { int keep = cf.Bd; CellFmt n = sty.F.Clone(); n.Bd = keep; fm[Sheet.Key(r, c)] = n; cf = n; }
                                int b = sty.Bd;
                                if ((b & CellFmt.Bo) != 0) cf.Bd |= CellFmt.Bo | (b & 32);
                                if ((b & CellFmt.R) != 0) cf.Bd |= CellFmt.R | (b & 128);
                                if ((b & CellFmt.T) != 0) { if (r > 0) at(r - 1, c).Bd |= CellFmt.Bo | ((b & 16) << 1); else cf.Bd |= CellFmt.T | (b & 16); }
                                if ((b & CellFmt.L) != 0) { if (c > 0) at(r, c - 1).Bd |= CellFmt.R | ((b & 64) << 1); else cf.Bd |= CellFmt.L | (b & 64); }
                            }
                            if (!string.IsNullOrEmpty(raw) || (sty != null && (sty.F != null || sty.Bd != 0))) { if (r > maxR) maxR = r; if (c > maxC) maxC = c; }
                        }
                    }
                }
                List<long> empty = new List<long>();
                foreach (KeyValuePair<long, CellFmt> kv in fm) if (kv.Value.IsEmpty) empty.Add(kv.Key);
                foreach (long k in empty) fm.Remove(k);
            }
        }
        void OpenXlsx(string file)
        {
            Dictionary<long, string> cells; Dictionary<long, CellFmt> fm; Dictionary<int, double> widths; int maxR, maxC;
            LoadXlsx(file, out cells, out fm, out widths, out maxR, out maxC);
            int nc = Math.Max(defCols, Math.Min(MaxCols, maxC + 1)), nr = defRows;
            if (maxR + 1 > defRows) { if (!AskOverLimit(file, maxR + 1)) return; nr = maxR + 1; }
            sheet.Cells = cells; fmts = fm;
            rows = nr; cols = nc;
            LeaveDb();
            path = file; enc = new UTF8Encoding(true); delim = ','; plain = false;
            ResetDoc();
            double unit = scale * zoom / 100.0;
            foreach (KeyValuePair<int, double> kv in widths)
                if (kv.Key < grid.ColumnCount) grid.Columns[kv.Key].Width = Math.Max(8, (int)Math.Round((kv.Value * 7 + 5) * unit));
            Msg(Path.GetFileName(file) + L.T(" を開きました (Excel ブック, ") + (maxR + 1) + L.T(" 行。最初のシートだけを読み込みます)"));
        }

        // ---- SQLite データベース (.db) を表として開いて編集する
        // 1 行目に列名、A 列に rowid (行の番号) を置き、2 行目からデータ。保存時は開いたときとの差分だけを書き込む
        static readonly HashSet<string> DbExts = new HashSet<string>(new string[] { ".db", ".sqlite", ".sqlite3", ".db3" });
        internal static bool IsSqliteFile(string f)
        {
            try
            {
                using (FileStream fs = File.OpenRead(f))
                {
                    byte[] b = new byte[16];
                    return fs.Read(b, 0, 16) == 16 && Encoding.ASCII.GetString(b, 0, 15) == "SQLite format 3" && b[15] == 0;
                }
            }
            catch (Exception) { return false; }
        }
        static string Qid(string id) { return "\"" + id.Replace("\"", "\"\"") + "\""; }
        static string DbRaw(object v)
        {
            if (v == null) return null;
            if (v is long) return ((long)v).ToString(CultureInfo.InvariantCulture);
            if (v is double) return ((double)v).ToString("R", CultureInfo.InvariantCulture);
            DbBlob b = v as DbBlob;
            if (b != null) return "[BLOB " + b.Length + " bytes]";
            string s = (string)v;
            return s.Length == 0 ? null : EscLine(s);
        }
        // 列の型名から、SQLite と同じ規則で「型の傾向」を決める
        static string Affinity(string decl)
        {
            string t = (decl ?? "").ToUpperInvariant();
            if (t.Contains("INT")) return "INTEGER";
            if (t.Contains("CHAR") || t.Contains("CLOB") || t.Contains("TEXT")) return "TEXT";
            if (t.Length == 0 || t.Contains("BLOB")) return "NONE";
            if (t.Contains("REAL") || t.Contains("FLOA") || t.Contains("DOUB")) return "REAL";
            return "NUMERIC";
        }
        // セルの中身を、データベースに書き込む値にする (null = NULL)
        object DbValue(int r, int c, int col, out string error)
        {
            error = null;
            string raw = sheet.Raw(r, c);
            if (raw == null) return null;
            string s;
            if (Sheet.IsFormula(raw))
            {
                object v = sheet.Eval(r, c);
                if (v is Err) { error = L.T("数式がエラーのため書き込めません: ") + Sheet.ColName(c) + (r + 1) + " (" + v + ")"; return null; }
                if (v is double) return (double)v == Math.Floor((double)v) && Math.Abs((double)v) < 9e15 ? (object)(long)(double)v : v;
                s = Sheet.Fmt(v);
            }
            else s = UnescLine(raw);
            if (s.Length == 0) return null;
            string aff = Affinity(col < dbTypes.Count ? dbTypes[col] : "");
            if (aff == "TEXT") return s;
            long l; double d; bool pc;
            if (aff == "NONE")
            {
                if (!FillSeries.IsPlainNumber(s, out d, out pc) || pc) return s;
            }
            if (long.TryParse(s.Trim(), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out l)) return aff == "REAL" ? (object)(double)l : l;
            if (double.TryParse(s.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out d) && !double.IsInfinity(d) && !double.IsNaN(d)) return d;
            return s;
        }
        // テストのときは画面に出さずにステータスへ
        void DbAlert(string text, bool warn)
        {
            if (testMode || Automated) { Msg(text.Replace("\n", " ")); return; }
            MessageBox.Show(this, text, App, MessageBoxButtons.OK, warn ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
        }
        internal bool OpenDb(string file, string table)
        {
            List<string[]> tables = new List<string[]>();
            List<object[]> data; string[] names;
            Dictionary<string, string> types = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            string kind, rowidName = null;
            try
            {
                using (SqliteDb db = new SqliteDb(file, false))
                {
                    string[] nm;
                    foreach (object[] r in db.Query("SELECT name, type, sql FROM sqlite_master WHERE type IN ('table','view') AND substr(name, 1, 7) <> 'sqlite_' ORDER BY CASE type WHEN 'table' THEN 0 ELSE 1 END, name", out nm))
                        tables.Add(new string[] { Convert.ToString(r[0]), Convert.ToString(r[1]), Convert.ToString(r[2]) });
                    if (tables.Count == 0) { DbAlert(L.T("このデータベースには、表示できるテーブルがありません。"), false); return false; }
                    // 指定がなければ、最初の「編集できるテーブル」を開く
                    string[] t = tables.Find(delegate(string[] x) { return x[0] == table; })
                        ?? tables.Find(delegate(string[] x) { return x[1] == "table" && !Regex.IsMatch(x[2] ?? "", @"WITHOUT\s+ROWID", RegexOptions.IgnoreCase); })
                        ?? tables[0];
                    table = t[0]; kind = t[1];
                    foreach (object[] r in db.Query("PRAGMA table_info(" + Qid(table) + ")", out nm)) types[Convert.ToString(r[1])] = Convert.ToString(r[2]);
                    if (kind == "table" && !Regex.IsMatch(t[2] ?? "", @"WITHOUT\s+ROWID", RegexOptions.IgnoreCase))
                        foreach (string cand in new string[] { "_rowid_", "rowid", "oid" })
                            if (!types.ContainsKey(cand)) { rowidName = cand; break; }
                    data = db.Query("SELECT " + (rowidName != null ? rowidName + ", " : "") + "* FROM " + Qid(table), out names);
                }
            }
            catch (DllNotFoundException)
            {
                DbAlert(L.T("この Windows には SQLite (winsqlite3.dll) が入っていないため、データベースを開けません。\nWindows 10 以降が必要です。"), true);
                return false;
            }
            catch (Exception ex)
            {
                DbAlert(L.T("データベースを開けませんでした。\n") + ex.Message, true);
                return false;
            }
            int off = rowidName != null ? 1 : 0, ncol = names.Length - off;
            if (ncol + off > MaxCols) { DbAlert(L.T("列が多すぎるため開けません (最大 ") + MaxCols + L.T(" 列)"), true); return false; }
            int need = data.Count + 1, nr = Math.Max(defRows, need);
            if (need > defRows && !AskOverLimit(file, need)) return false;
            Dictionary<long, string> cells = new Dictionary<long, string>();
            Dictionary<long, CellFmt> fm = new Dictionary<long, CellFmt>();
            Dictionary<long, string[]> orig = new Dictionary<long, string[]>();
            if (off == 1) cells[Sheet.Key(0, 0)] = "rowid";
            for (int i = 0; i < ncol; i++) cells[Sheet.Key(0, i + off)] = EscLine(names[i + off]);
            for (int i = 0; i < ncol + off; i++)
            {
                CellFmt h = new CellFmt(); h.B = true; h.Bg = unchecked((int)0xFFE3EAE5); h.Bd = CellFmt.Bo;
                fm[Sheet.Key(0, i)] = h;
            }
            for (int k = 0; k < data.Count; k++)
            {
                object[] r = data[k];
                string[] raws = new string[ncol];
                for (int i = 0; i < ncol; i++) { raws[i] = DbRaw(r[i + off]); if (raws[i] != null) cells[Sheet.Key(k + 1, i + off)] = raws[i]; }
                if (off == 1)
                {
                    long id = Convert.ToInt64(r[0], CultureInfo.InvariantCulture);
                    cells[Sheet.Key(k + 1, 0)] = id.ToString(CultureInfo.InvariantCulture);
                    CellFmt g = new CellFmt(); g.Fg = unchecked((int)0xFF8A8F8C); fm[Sheet.Key(k + 1, 0)] = g;
                    orig[id] = raws;
                }
            }
            if (dbPath == null || !string.Equals(Path.GetFullPath(dbPath), Path.GetFullPath(file), StringComparison.OrdinalIgnoreCase)) dbBackedUp = false;
            dbPath = file; dbTable = table; dbRowid = rowidName ?? "_rowid_"; dbHasRowid = off == 1; dbReadOnly = off == 0; dbOrig = orig;
            dbCols = new List<string>(); dbTypes = new List<string>();
            for (int i = 0; i < ncol; i++) { string n = names[i + off]; string ty; dbCols.Add(n); dbTypes.Add(types.TryGetValue(n, out ty) ? ty : ""); }
            sheet.Cells = cells; fmts = fm;
            rows = nr; cols = Math.Max(defCols, ncol + off);
            path = file; enc = new UTF8Encoding(true); delim = ','; plain = false;
            miHeader.Checked = true;
            if (!miFreeze.Checked) miFreeze.Checked = true;
            ResetDoc();
            ApplyFreeze();
            FitDbColumns(ncol + off);
            dbSyncing = true;
            try
            {
                dbCombo.Items.Clear();
                foreach (string[] t in tables) dbCombo.Items.Add(t[0]);
                dbCombo.SelectedItem = table;
            }
            finally { dbSyncing = false; }
            foreach (ToolStripItem it in dbItems) it.Visible = true;
            UpdateTitle();
            Msg(Path.GetFileName(file) + L.T(" のテーブル「") + table + L.T("」を開きました (") + data.Count.ToString("N0") + L.T(" 行") +
                (dbReadOnly ? (kind == "view" ? L.T("、ビューのため表示のみ") : L.T("、rowid のないテーブルのため表示のみ")) : L.T("。Ctrl+S でデータベースに保存")) + ")");
            return true;
        }
        internal class TableInfo { public string Name, Kind, Sql; public bool ReadOnly; public long Rows; public List<string> Cols = new List<string>(); }
        internal List<TableInfo> ListTables(string file)
        {
            List<TableInfo> list = new List<TableInfo>();
            using (SqliteDb db = new SqliteDb(file, false))
            {
                string[] nm;
                foreach (object[] r in db.Query("SELECT name, type, sql FROM sqlite_master WHERE type IN ('table','view') AND substr(name, 1, 7) <> 'sqlite_' ORDER BY CASE type WHEN 'table' THEN 0 ELSE 1 END, name", out nm))
                {
                    TableInfo t = new TableInfo();
                    t.Name = Convert.ToString(r[0]); t.Kind = Convert.ToString(r[1]); t.Sql = Convert.ToString(r[2]);
                    list.Add(t);
                }
                foreach (TableInfo t in list)
                {
                    HashSet<string> names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    foreach (object[] r in db.Query("PRAGMA table_info(" + Qid(t.Name) + ")", out nm)) { string c = Convert.ToString(r[1]); t.Cols.Add(c); names.Add(c); }
                    t.ReadOnly = t.Kind != "table" || Regex.IsMatch(t.Sql ?? "", @"WITHOUT\s+ROWID", RegexOptions.IgnoreCase)
                        || (names.Contains("_rowid_") && names.Contains("rowid") && names.Contains("oid"));
                    try { t.Rows = Convert.ToInt64(db.Query("SELECT count(*) FROM " + Qid(t.Name), out nm)[0][0], CultureInfo.InvariantCulture); }
                    catch (Exception) { t.Rows = -1; }
                }
            }
            return list;
        }
        // 表の一覧から選ぶ。表が 1 つだけならそのまま返す。cancelled = 開くのをやめた
        internal string PickTable(string file, string current, out bool cancelled)
        {
            cancelled = true;
            List<TableInfo> tables;
            try { tables = ListTables(file); }
            catch (DllNotFoundException)
            {
                DbAlert(L.T("この Windows には SQLite (winsqlite3.dll) が入っていないため、データベースを開けません。\nWindows 10 以降が必要です。"), true);
                return null;
            }
            catch (Exception ex) { DbAlert(L.T("データベースを開けませんでした。\n") + ex.Message, true); return null; }
            if (tables.Count == 0) { DbAlert(L.T("このデータベースには、表示できるテーブルがありません。"), false); return null; }
            cancelled = false;
            if (tables.Count == 1) return tables[0].Name;
            using (TablePicker pk = new TablePicker(this, file, tables, current))
            {
                DialogResult r = Visible ? pk.ShowDialog(this) : pk.ShowDialog();
                if (r != DialogResult.OK || pk.Selected == null) { cancelled = true; return null; }
                return pk.Selected;
            }
        }
        internal class TablePicker : Form
        {
            string file; List<TableInfo> all; ListView lv, pv; TextBox filter; Label pvLabel; Button ok;
            float sc;
            public TablePicker(MainForm owner, string file, List<TableInfo> tables, string current)
            {
                this.file = file; all = tables; sc = owner.scale;
                Text = L.T("表を選んで開く") + " - " + Path.GetFileName(file); Icon = AppIcon();
                Font = owner.Font; ShowInTaskbar = false; MinimizeBox = false; KeyPreview = true;
                StartPosition = owner.Visible ? FormStartPosition.CenterParent : FormStartPosition.CenterScreen;
                ClientSize = new Size((int)(760 * sc), (int)(560 * sc));
                MinimumSize = new Size((int)(480 * sc), (int)(380 * sc));
                TableLayoutPanel root = new TableLayoutPanel();
                root.Dock = DockStyle.Fill; root.Padding = new Padding((int)(10 * sc)); root.ColumnCount = 1; root.RowCount = 6;
                root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                root.RowStyles.Add(new RowStyle(SizeType.Percent, 55));
                root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                root.RowStyles.Add(new RowStyle(SizeType.Percent, 45));
                root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                Label info = new Label(); info.AutoSize = true; info.Margin = new Padding(0, 0, 0, (int)(6 * sc));
                int ed = 0; foreach (TableInfo t in tables) if (!t.ReadOnly) ed++;
                info.Text = Path.GetFileName(file) + L.T(" には ") + tables.Count + L.T(" 個の表があります (編集できるもの ") + ed + L.T(" 個)。開く表を選んでください。");
                FlowLayoutPanel fr = new FlowLayoutPanel(); fr.AutoSize = true; fr.Dock = DockStyle.Fill; fr.Margin = new Padding(0, 0, 0, (int)(6 * sc));
                Label fl = new Label(); fl.Text = L.T("絞り込み:"); fl.AutoSize = true; fl.Margin = new Padding(0, (int)(5 * sc), (int)(6 * sc), 0);
                filter = new TextBox(); filter.Width = (int)(260 * sc);
                fr.Controls.Add(fl); fr.Controls.Add(filter);
                lv = new ListView(); lv.Dock = DockStyle.Fill; lv.View = View.Details; lv.FullRowSelect = true; lv.MultiSelect = false; lv.HideSelection = false; lv.GridLines = true;
                lv.Columns.Add(L.T("表の名前"), (int)(170 * sc));
                lv.Columns.Add(L.T("種類"), (int)(130 * sc));
                lv.Columns.Add(L.T("行数"), (int)(70 * sc), HorizontalAlignment.Right);
                lv.Columns.Add(L.T("列"), (int)(340 * sc));
                pvLabel = new Label(); pvLabel.AutoSize = true; pvLabel.Margin = new Padding(0, (int)(8 * sc), 0, (int)(4 * sc));
                pv = new ListView(); pv.Dock = DockStyle.Fill; pv.View = View.Details; pv.FullRowSelect = true; pv.GridLines = true; pv.HeaderStyle = ColumnHeaderStyle.Nonclickable;
                FlowLayoutPanel bp = new FlowLayoutPanel(); bp.AutoSize = true; bp.Dock = DockStyle.Fill; bp.FlowDirection = FlowDirection.RightToLeft; bp.Margin = new Padding(0, (int)(8 * sc), 0, 0);
                Button cancel = new Button(); cancel.Text = L.T("キャンセル"); cancel.AutoSize = true; cancel.DialogResult = DialogResult.Cancel;
                ok = new Button(); ok.Text = L.T("開く"); ok.AutoSize = true; ok.DialogResult = DialogResult.OK;
                bp.Controls.Add(cancel); bp.Controls.Add(ok);
                root.Controls.Add(info, 0, 0); root.Controls.Add(fr, 0, 1); root.Controls.Add(lv, 0, 2);
                root.Controls.Add(pvLabel, 0, 3); root.Controls.Add(pv, 0, 4); root.Controls.Add(bp, 0, 5);
                Controls.Add(root);
                AcceptButton = ok; CancelButton = cancel;
                filter.TextChanged += delegate { Fill(); };
                filter.KeyDown += delegate(object o, KeyEventArgs e) { if (e.KeyCode == Keys.Down && lv.Items.Count > 0) { e.SuppressKeyPress = true; lv.Focus(); } };
                lv.SelectedIndexChanged += delegate { ShowPreview(); };
                lv.DoubleClick += delegate { if (Selected != null) { DialogResult = DialogResult.OK; Close(); } };
                Shown += delegate { lv.Focus(); };
                Fill();
                TableInfo first = tables.Find(delegate(TableInfo t) { return t.Name == current; }) ?? tables.Find(delegate(TableInfo t) { return !t.ReadOnly; }) ?? tables[0];
                SelectTable(first.Name);
            }
            public string Selected { get { return lv.SelectedItems.Count > 0 ? ((TableInfo)lv.SelectedItems[0].Tag).Name : null; } }
            public int ListCount { get { return lv.Items.Count; } }
            public int PreviewRows { get { return pv.Items.Count; } }
            public int PreviewCols { get { return pv.Columns.Count; } }
            public string PreviewTitle { get { return pvLabel.Text; } }
            public string Filter { set { filter.Text = value; } }
            static string KindText(TableInfo t)
            {
                if (t.Kind == "view") return L.T("ビュー (表示のみ)");
                return t.ReadOnly ? L.T("テーブル (表示のみ)") : L.T("テーブル");
            }
            void Fill()
            {
                string q = filter.Text.Trim(), keep = Selected;
                lv.BeginUpdate();
                lv.Items.Clear();
                foreach (TableInfo t in all)
                {
                    bool hit = q.Length == 0 || t.Name.IndexOf(q, StringComparison.OrdinalIgnoreCase) >= 0
                        || t.Cols.Exists(delegate(string c) { return c.IndexOf(q, StringComparison.OrdinalIgnoreCase) >= 0; });
                    if (!hit) continue;
                    ListViewItem it = new ListViewItem(new string[] { t.Name, KindText(t), t.Rows < 0 ? "?" : t.Rows.ToString("N0"), string.Join(", ", t.Cols.ToArray()) });
                    it.Tag = t;
                    if (t.ReadOnly) it.ForeColor = Color.DimGray;
                    lv.Items.Add(it);
                }
                lv.EndUpdate();
                ok.Enabled = lv.Items.Count > 0;
                if (keep != null) SelectTable(keep);
                if (lv.SelectedItems.Count == 0 && lv.Items.Count > 0) lv.Items[0].Selected = true;
                if (lv.Items.Count == 0) { pv.Items.Clear(); pv.Columns.Clear(); pvLabel.Text = L.T("一致する表がありません"); }
            }
            public void SelectTable(string name)
            {
                foreach (ListViewItem it in lv.Items)
                    if (((TableInfo)it.Tag).Name == name) { it.Selected = true; it.Focused = true; it.EnsureVisible(); ShowPreview(); return; }
            }
            void ShowPreview()
            {
                if (lv.SelectedItems.Count == 0) return;
                TableInfo t = (TableInfo)lv.SelectedItems[0].Tag;
                pv.BeginUpdate();
                pv.Items.Clear(); pv.Columns.Clear();
                try
                {
                    string[] names; List<object[]> rows;
                    using (SqliteDb db = new SqliteDb(file, false)) rows = db.Query("SELECT * FROM " + Qid(t.Name) + " LIMIT 5", out names);
                    foreach (string n in names) pv.Columns.Add(n);
                    foreach (object[] r in rows)
                    {
                        string[] cells = new string[r.Length];
                        for (int i = 0; i < r.Length; i++)
                        {
                            string v = r[i] == null ? "NULL" : UnescLine(DbRaw(r[i]) ?? "");
                            v = v.Replace("\r", " ").Replace("\n", " ");
                            cells[i] = v.Length > 80 ? v.Substring(0, 80) + "…" : v;
                        }
                        pv.Items.Add(new ListViewItem(cells));
                    }
                    int cap = (int)(240 * sc);
                    for (int i = 0; i < pv.Columns.Count; i++)
                    {
                        pv.AutoResizeColumn(i, rows.Count > 0 ? ColumnHeaderAutoResizeStyle.ColumnContent : ColumnHeaderAutoResizeStyle.HeaderSize);
                        int w = pv.Columns[i].Width;
                        pv.AutoResizeColumn(i, ColumnHeaderAutoResizeStyle.HeaderSize);
                        pv.Columns[i].Width = Math.Min(cap, Math.Max(w, pv.Columns[i].Width));
                    }
                    pvLabel.Text = L.T("「") + t.Name + L.T("」の中身 (先頭 ") + rows.Count + L.T(" 行 / 全 ") + (t.Rows < 0 ? "?" : t.Rows.ToString("N0")) + L.T(" 行)");
                }
                catch (Exception ex) { pvLabel.Text = L.T("中身を読み込めませんでした: ") + ex.Message; }
                pv.EndUpdate();
            }
        }
        void FitDbColumns(int n)
        {
            int ur, uc; sheet.Used(out ur, out uc);
            int lo = (int)(48 * scale * zoom / 100f), hi = (int)(320 * scale * zoom / 100f);
            for (int c = 0; c < n && c < grid.ColumnCount; c++)
            {
                int w = lo;
                for (int r = 0; r <= Math.Min(ur, 300); r++)
                {
                    string t = sheet.Display(r, c);
                    if (t.Length == 0) continue;
                    if (t.Length > 60) t = t.Substring(0, 60);
                    w = Math.Max(w, TextRenderer.MeasureText(t, r == 0 ? StyleFont(1) : grid.Font).Width + (int)(14 * scale));
                }
                grid.Columns[c].Width = Math.Min(hi, w);
            }
        }
        void LeaveDb()
        {
            if (dbPath == null) return;
            dbPath = null; dbTable = null; dbOrig = new Dictionary<long, string[]>();
            foreach (ToolStripItem it in dbItems) it.Visible = false;
        }
        void SwitchTable(string name)
        {
            if (dbPath == null || name == dbTable) return;
            if (!ConfirmDiscard() || !OpenDb(dbPath, name))
            {
                dbSyncing = true;
                try { dbCombo.SelectedItem = dbTable; } finally { dbSyncing = false; }
            }
        }
        internal bool SaveDb()
        {
            grid.EndEdit();
            if (dbReadOnly)
            {
                DbAlert(L.T("このテーブルは表示のみのため、データベースには保存できません。\n(ビューや rowid のないテーブルは編集に対応していません)\n\nF12 (名前を付けて保存) で CSV や Excel に書き出せます。"), false);
                return false;
            }
            CultureInfo inv = CultureInfo.InvariantCulture;
            int ncol = dbCols.Count, ur, uc;
            sheet.Used(out ur, out uc);
            List<string> sqls = new List<string>(); List<object[]> argss = new List<object[]>();
            HashSet<long> seen = new HashSet<long>();
            int nUp = 0, nIns = 0, nDel = 0; bool beyond = false;
            string T = Qid(dbTable), err;
            for (int r = 1; r <= ur; r++)
            {
                string rid = sheet.Raw(r, 0);
                bool any = false;
                for (int i = 0; i < ncol; i++) if (sheet.Raw(r, i + 1) != null) any = true;
                for (int c = ncol + 1; c <= uc; c++) if (sheet.Raw(r, c) != null) beyond = true;
                if (rid == null && !any) continue;
                long id = 0;
                if (rid != null)
                {
                    if (!long.TryParse(UnescLine(rid).Trim(), NumberStyles.AllowLeadingSign, inv, out id))
                    { DbAlert(L.T("A 列の rowid が数値ではありません: ") + "A" + (r + 1), true); return false; }
                    if (!seen.Add(id)) { DbAlert(L.T("A 列の rowid が重複しています: ") + "A" + (r + 1) + " (" + id + ")", true); return false; }
                }
                string[] o;
                if (rid != null && dbOrig.TryGetValue(id, out o))
                {
                    List<string> sets = new List<string>(); List<object> args = new List<object>();
                    for (int i = 0; i < ncol; i++)
                    {
                        if (sheet.Raw(r, i + 1) == o[i]) continue;
                        object v = DbValue(r, i + 1, i, out err);
                        if (err != null) { DbAlert(err, true); return false; }
                        sets.Add(Qid(dbCols[i]) + " = ?"); args.Add(v);
                    }
                    if (sets.Count == 0) continue;
                    args.Add(id);
                    sqls.Add("UPDATE " + T + " SET " + string.Join(", ", sets.ToArray()) + " WHERE " + dbRowid + " = ?"); argss.Add(args.ToArray()); nUp++;
                }
                else
                {
                    List<string> cn = new List<string>(); List<object> args = new List<object>();
                    if (rid != null) { cn.Add(dbRowid); args.Add(id); }
                    for (int i = 0; i < ncol; i++)
                    {
                        if (sheet.Raw(r, i + 1) == null) continue;
                        object v = DbValue(r, i + 1, i, out err);
                        if (err != null) { DbAlert(err, true); return false; }
                        cn.Add(Qid(dbCols[i])); args.Add(v);
                    }
                    if (cn.Count == 0) sqls.Add("INSERT INTO " + T + " DEFAULT VALUES");
                    else
                    {
                        string[] qs = new string[cn.Count];
                        for (int i = 0; i < qs.Length; i++) qs[i] = "?";
                        sqls.Add("INSERT INTO " + T + " (" + string.Join(", ", cn.ToArray()) + ") VALUES (" + string.Join(", ", qs) + ")");
                    }
                    argss.Add(args.ToArray()); nIns++;
                }
            }
            foreach (long id in dbOrig.Keys)
                if (!seen.Contains(id)) { sqls.Add("DELETE FROM " + T + " WHERE " + dbRowid + " = ?"); argss.Add(new object[] { id }); nDel++; }
            if (sqls.Count == 0)
            {
                modified = false; UpdateTitle();
                Msg(L.T("データベースに書き込む変更はありません"));
                return true;
            }
            string summary = L.T("更新 ") + nUp + L.T(" 行 / 追加 ") + nIns + L.T(" 行 / 削除 ") + nDel + L.T(" 行");
            if (!testMode)
            {
                string text = Path.GetFileName(dbPath) + L.T(" のテーブル「") + dbTable + L.T("」に書き込みます。\n\n") + summary + "\n\n" +
                    (beyond ? L.T("※ テーブルの列より右にある内容は書き込まれません。\n") : "") +
                    (!dbBackedUp ? L.T("書き込む前に、元のファイルを「") + Path.GetFileName(dbPath) + L.T(".bak」としてコピーしておきます。\n") : "") +
                    L.T("\nよろしいですか?");
                if (MessageBox.Show(this, text, App, MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK) return false;
            }
            try
            {
                if (!dbBackedUp) { File.Copy(dbPath, dbPath + ".bak", true); dbBackedUp = true; }
                using (SqliteDb db = new SqliteDb(dbPath, true))
                {
                    db.Exec("BEGIN IMMEDIATE");
                    try
                    {
                        for (int i = 0; i < sqls.Count; i++) db.Exec(sqls[i], argss[i]);
                        db.Exec("COMMIT");
                    }
                    catch (Exception)
                    {
                        try { db.Exec("ROLLBACK"); } catch (Exception) { }
                        throw;
                    }
                }
            }
            catch (Exception ex)
            {
                DbAlert(L.T("データベースに書き込めませんでした。データベースは変更されていません。\n") + ex.Message, true);
                return false;
            }
            int cr = grid.CurrentCell != null ? grid.CurrentCell.RowIndex : 0, cc = grid.CurrentCell != null ? grid.CurrentCell.ColumnIndex : 0;
            int fr = grid.FirstDisplayedScrollingRowIndex;
            if (!OpenDb(dbPath, dbTable)) return true;
            try
            {
                if (cr < rows && cc < cols) grid.CurrentCell = Cell(cc, cr);
                if (fr > 0 && fr < grid.RowCount) grid.FirstDisplayedScrollingRowIndex = fr;
            }
            catch (Exception) { }
            Msg(L.T("データベースに書き込みました (") + summary + ")");
            return true;
        }
        public void DbScanMode(string outFile)
        {
            testMode = true;
            Shown += delegate
            {
                System.Windows.Forms.Timer tm = new System.Windows.Forms.Timer();
                tm.Interval = 300;
                tm.Tick += delegate
                {
                    tm.Stop();
                    StringBuilder log = new StringBuilder();
                    try
                    {
                        string file = dbPath;
                        List<TableInfo> ti = ListTables(file);
                        log.AppendLine("表=" + ti.Count + " 最初に開いた表=" + dbTable);
                        using (TablePicker pk = new TablePicker(this, file, ti, null))
                        {
                            pk.StartPosition = FormStartPosition.Manual; pk.Location = new Point(-4000, -4000); pk.Show(this); Application.DoEvents();
                            log.AppendLine("選ぶ画面: 最初の選択=" + pk.Selected + " 一覧=" + pk.ListCount + " 中身=" + pk.PreviewRows + " 行 × " + pk.PreviewCols + " 列");
                            foreach (TableInfo t in ti) { pk.SelectTable(t.Name); log.AppendLine("  " + t.Name + ": 中身=" + pk.PreviewRows + " 行 × " + pk.PreviewCols + " 列"); }
                            pk.Close();
                        }
                        foreach (TableInfo t in ti)
                        {
                            bool opened = OpenDb(file, t.Name);
                            int ur, uc; sheet.Used(out ur, out uc);
                            int dataRows = 0; for (int r = 1; r <= ur; r++) { bool any = false; for (int c = 0; c <= uc && !any; c++) any = sheet.Raw(r, c) != null; if (any) dataRows++; }
                            bool saved = SaveDb();
                            log.AppendLine(t.Name + ": 開いた=" + opened + " 表の行数=" + t.Rows + " 読み込んだ行=" + dataRows + " 列=" + dbCols.Count + " 表示のみ=" + dbReadOnly + " → 保存=" + saved + " [" + stMsg.Text + "]");
                        }
                    }
                    catch (Exception ex) { log.AppendLine("EXCEPTION " + ex); }
                    File.WriteAllText(outFile, log.ToString(), new UTF8Encoding(false));
                    modified = false; Close();
                };
                tm.Start();
            };
        }
        // 動作確認用: --dbtest out.txt file.db
        public void DbTestMode(string outFile)
        {
            testMode = true;
            Shown += delegate
            {
                System.Windows.Forms.Timer tm = new System.Windows.Forms.Timer();
                tm.Interval = 400;
                tm.Tick += delegate
                {
                    tm.Stop();
                    StringBuilder log = new StringBuilder();
                    Func<int, string> rowText = delegate(int r)
                    {
                        List<string> o = new List<string>();
                        for (int c = 0; c <= dbCols.Count; c++) o.Add(sheet.Raw(r, c) ?? "∅");
                        return string.Join(" | ", o.ToArray());
                    };
                    Func<string, int> findRow = delegate(string id)
                    {
                        int ur, uc; sheet.Used(out ur, out uc);
                        for (int r = 1; r <= ur; r++) if (sheet.Raw(r, 0) == id) return r;
                        return -1;
                    };
                    try
                    {
                        int ur, uc;
                        log.AppendLine("開いた: db=" + (dbPath != null) + " テーブル=" + dbTable + " 表示のみ=" + dbReadOnly + " タイトル=" + Text + " 一覧=" + dbCombo.Items.Count + " 表示=" + dbItems[2].Visible);
                        sheet.Used(out ur, out uc);
                        for (int r = 0; r <= ur; r++) log.AppendLine("  " + rowText(r));
                        log.AppendLine("型=" + string.Join(",", dbTypes.ToArray()) + " 固定=" + miFreeze.Checked + " msg=" + stMsg.Text);
                        {
                            List<TableInfo> ti = ListTables(dbPath);
                            List<string> tl = new List<string>();
                            foreach (TableInfo t in ti) tl.Add(t.Name + "(" + t.Kind + ", " + t.Rows + " 行, " + t.Cols.Count + " 列" + (t.ReadOnly ? ", 表示のみ" : "") + ")");
                            log.AppendLine("表の一覧: " + string.Join(" / ", tl.ToArray()));
                            using (TablePicker pk = new TablePicker(this, dbPath, ti, null))
                            {
                                pk.StartPosition = FormStartPosition.Manual; pk.Location = new Point(-4000, -4000); pk.Show(this); Application.DoEvents();
                                log.AppendLine("選ぶ画面: 最初の選択=" + pk.Selected + " 一覧=" + pk.ListCount + " 中身=" + pk.PreviewRows + " 行 × " + pk.PreviewCols + " 列 [" + pk.PreviewTitle + "]");
                                pk.SelectTable("adults"); log.AppendLine("  adults を選ぶ: 中身=" + pk.PreviewRows + " 行 × " + pk.PreviewCols + " 列");
                                pk.Filter = "theme"; log.AppendLine("  「theme」で絞り込み (中身で検索しない): 一覧=" + pk.ListCount);
                                pk.Filter = "k"; log.AppendLine("  「k」で絞り込み (列名 k に一致): 一覧=" + pk.ListCount + " 選択=" + pk.Selected);
                                pk.Filter = "zzz"; log.AppendLine("  一致なし: 一覧=" + pk.ListCount + " [" + pk.PreviewTitle + "]");
                                pk.Filter = ""; pk.SelectTable("users"); Application.DoEvents();
                                using (Bitmap bmp = new Bitmap(pk.Width, pk.Height)) { pk.DrawToBitmap(bmp, new Rectangle(0, 0, pk.Width, pk.Height)); bmp.Save(outFile + ".png"); }
                                pk.Close();
                            }
                        }
                        grid.CurrentCell = Cell(0, 0); grid.BeginEdit(false); log.AppendLine("見出しの編集=" + grid.IsCurrentCellInEditMode + " (" + stMsg.Text + ")");
                        // 変更: id 2 の名前と年齢 (数式)、id 3 を削除、新しい行を追加
                        int r2 = findRow("2");
                        SetCell(r2, 2, "Bob (edited)"); SetCell(r2, 3, "=20+11"); SetCell(r2, 5, "00777");
                        int r3 = findRow("3");
                        grid.ClearSelection(); grid.CurrentCell = Cell(1, r3); SelectRect(r3, 0, r3, cols - 1); Structure(true, false);
                        sheet.Used(out ur, out uc);
                        SetCell(ur + 1, 2, "New user"); SetCell(ur + 1, 3, "40"); SetCell(ur + 1, 4, "88.5"); SetCell(ur + 1, 5, "00123");
                        log.AppendLine("保存前: 変更あり=" + modified + " 戻る=" + undoBtn.Enabled);
                        bool ok = SaveDb();
                        log.AppendLine("保存=" + ok + " msg=" + stMsg.Text + " 変更あり=" + modified + " .bak=" + File.Exists(dbPath + ".bak"));
                        sheet.Used(out ur, out uc);
                        for (int r = 0; r <= ur; r++) log.AppendLine("  " + rowText(r));
                        log.AppendLine("2 回目の保存 (変更なし)=" + SaveDb() + " msg=" + stMsg.Text);
                        // エラーの検出
                        SetCell(1, 3, "=1/0"); log.AppendLine("数式エラー=" + SaveDb() + " msg=" + stMsg.Text); DoUndo();
                        SetCell(2, 0, sheet.Raw(1, 0)); log.AppendLine("rowid 重複=" + SaveDb() + " msg=" + stMsg.Text); DoUndo();
                        // ビューと WITHOUT ROWID
                        log.AppendLine("ビューへ切り替え=" + OpenDb(dbPath, "adults") + " 表示のみ=" + dbReadOnly + " 列=" + string.Join(",", dbCols.ToArray()) + " A1=" + sheet.Raw(0, 0) + " msg=" + stMsg.Text);
                        log.AppendLine("ビューで保存=" + SaveDb() + " msg=" + stMsg.Text);
                        log.AppendLine("WITHOUT ROWID=" + OpenDb(dbPath, "settings") + " 表示のみ=" + dbReadOnly + " B2=" + sheet.Raw(1, 1));
                        OpenDb(dbPath, "users");
                        log.AppendLine("CSV で上書きの防止: " + IsSqliteFile(dbPath) + " / csv=" + IsSqliteFile(Path.Combine(Path.GetDirectoryName(Application.ExecutablePath), "sample.csv")));
                        NewDoc(); log.AppendLine("新規作成で DB を閉じる: db=" + (dbPath != null) + " 表示=" + dbItems[2].Visible + " タイトル=" + Text);
                    }
                    catch (Exception ex) { log.AppendLine("EXCEPTION " + ex); }
                    File.WriteAllText(outFile, log.ToString(), new UTF8Encoding(false));
                    modified = false; Close();
                };
                tm.Start();
            };
        }

        // ---- コード / テキストを A 列でそのまま扱う
        static readonly HashSet<string> CodeExts = new HashSet<string>((".html .htm .xhtml .xml .svg .py .pyw .c .h .cpp .cc .cxx .hpp .cs .java .js .jsx .ts .tsx .css .scss .json " +
            ".php .rb .go .rs .swift .kt .sh .bat .cmd .ps1 .vb .vbs .bas .sql .md .yml .yaml .ini .toml .lua .pl .r .m .asm .s .mac").Split(' '));
        // 先頭が = や ' の行は、数式や文字列指定と解釈されないよう ' を足して保持する (保存時に外す)
        static string EscLine(string l) { return l.Length > 0 && (l[0] == '=' || l[0] == '\'') ? "'" + l : l; }
        static string UnescLine(string l) { return l.Length > 0 && l[0] == '\'' ? l.Substring(1) : l; }
        static List<string[]> PlainLines(string text, out string eol, out bool endNl)
        {
            eol = text.IndexOf("\r\n", StringComparison.Ordinal) >= 0 || text.IndexOf('\n') < 0 ? "\r\n" : "\n";
            string[] lines = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            int n = lines.Length;
            endNl = n > 0 && lines[n - 1].Length == 0;
            if (endNl) n--;
            List<string[]> data = new List<string[]>(n);
            for (int i = 0; i < n; i++) data.Add(new string[] { EscLine(lines[i]) });
            return data;
        }
        // 貼り付けや拡張子不明のファイルがコードかどうか: コードらしい行があり、表のようなタブ区切りではない
        internal static bool LooksLikeCode(string text)
        {
            int hits = 0, tabbed = 0, lines = 0, pos = 0;
            while (pos < text.Length && lines < 300)
            {
                int e = text.IndexOf('\n', pos);
                if (e < 0) e = text.Length;
                string l = text.Substring(pos, e - pos).TrimEnd('\r');
                pos = e + 1;
                if (l.Trim().Length == 0) continue;
                lines++;
                if (l.TrimStart().IndexOf('\t') > 0) tabbed++;
                if (Code.Detect(l) != 0) hits++;
            }
            return hits > 0 && tabbed * 2 <= lines;
        }
        static bool IsCodeFile(string ext, string text)
        {
            if (ext == ".csv" || ext == ".tsv" || ext == ".tab") return false;
            if (CodeExts.Contains(ext)) return true;
            return LooksLikeCode(text);
        }
        bool DocIsCode()
        {
            int ur, uc; sheet.Used(out ur, out uc);
            if (uc != 0) return false;
            for (int r = 0; r <= ur && r < 300; r++) if (RowLang(r) != 0) return true;
            return false;
        }
        string SerializePlain()
        {
            int ur, uc; sheet.Used(out ur, out uc);
            StringBuilder sb = new StringBuilder();
            for (int r = 0; r <= ur; r++)
            {
                int last = -1;
                for (int c = uc; c >= 0; c--) if (sheet.Raw(r, c) != null) { last = c; break; }
                for (int c = 0; c <= last; c++)
                {
                    if (c > 0) sb.Append('\t');
                    sb.Append(UnescLine(sheet.Raw(r, c) ?? ""));
                }
                if (r < ur || plainEndNl) sb.Append(plainEol);
            }
            return sb.ToString();
        }
        // コードの入っている A 列を、いちばん長い行が収まる幅に自動で合わせる
        void AutoFitCode()
        {
            if (!codeColor || grid.ColumnCount == 0 || monoFont == null) return;
            int ur, uc; sheet.Used(out ur, out uc);
            int max = 0; bool any = false;
            for (int r = 0; r <= ur && r < 20000; r++)
            {
                string v = sheet.Raw(r, 0);
                if (v == null || Sheet.IsFormula(v) || RowLang(r) == 0) continue;
                any = true;
                int w = 0;
                foreach (char ch in v) w += ch == '\t' ? 4 : (ch < 0x2000 || (ch >= 0xFF61 && ch <= 0xFF9F)) ? 1 : 2;
                if (w > max) max = w;
            }
            if (!any) return;
            int ten = TextRenderer.MeasureText("0000000000", monoFont, new Size(int.MaxValue, int.MaxValue), TextFormatFlags.NoPadding).Width;
            int want = Math.Max((int)(88 * scale * zoom / 100f), Math.Min((int)Math.Ceiling(max * ten / 10.0) + (int)(16 * scale), 6000));
            if (grid.Columns[0].Width != want) grid.Columns[0].Width = want;
        }

        // ---- コードの自動色分け
        string RowText(int r)
        {
            int ur, uc; sheet.Used(out ur, out uc);
            if (r > ur) return null;
            StringBuilder sb = null;
            for (int c = 0; c <= uc; c++)
            {
                string v = sheet.Raw(r, c);
                if (v == null || Sheet.IsFormula(v)) continue;
                if (sb == null) sb = new StringBuilder(); else sb.Append(' ');
                sb.Append(v);
            }
            return sb == null ? null : sb.ToString();
        }
        // その行の言語 (0=なし 1=HTML 2=C 3=Python 4=C#)。判定できない行は、すぐ上のコード行の言語を引き継ぐ
        internal int RowLang(int r)
        {
            List<int> pend = new List<int>();
            int res = 0, cur = r; bool skipped = false;
            while (cur >= 0 && pend.Count < 2000)
            {
                int v;
                if (langCache.TryGetValue(cur, out v)) { if (v == 0 && pend.Count > 0 && !skipped && RowText(cur) == null) { skipped = true; cur--; continue; } res = v; break; }
                string t = RowText(cur);
                if (t == null)
                {
                    langCache[cur] = 0;
                    if (pend.Count > 0 && !skipped) { skipped = true; cur--; continue; }
                    break;
                }
                int d = Code.Detect(t);
                if (d != 0) { langCache[cur] = d; res = d; break; }
                pend.Add(cur); skipped = false; cur--;
            }
            foreach (int q in pend) langCache[q] = res;
            return res;
        }
        void Grid_CellPainting(object s, DataGridViewCellPaintingEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
            CellFmt bf = fmts.Count > 0 ? GetFmt(e.RowIndex, e.ColumnIndex) : null;
            int bd = bf != null ? bf.Bd : 0;
            bool painted = PaintCode(e);
            if (bd == 0) return;
            if (!painted) e.Paint(e.ClipBounds, DataGridViewPaintParts.All);
            Rectangle rc = e.CellBounds;
            Graphics g = e.Graphics;
            Brush bdBrush = dark ? Brushes.Gainsboro : Brushes.Black;
            if ((bd & CellFmt.Bo) != 0) { int w = (bd & 32) != 0 ? 2 : 1; g.FillRectangle(bdBrush, rc.Left, rc.Bottom - w, rc.Width, w); }
            if ((bd & CellFmt.R) != 0) { int w = (bd & 128) != 0 ? 2 : 1; g.FillRectangle(bdBrush, rc.Right - w, rc.Top, w, rc.Height); }
            if ((bd & CellFmt.T) != 0) { int w = (bd & 16) != 0 ? 2 : 1; g.FillRectangle(bdBrush, rc.Left, rc.Top, rc.Width, w); }
            if ((bd & CellFmt.L) != 0) { int w = (bd & 64) != 0 ? 2 : 1; g.FillRectangle(bdBrush, rc.Left, rc.Top, w, rc.Height); }
            e.Handled = true;
        }
        bool PaintCode(DataGridViewCellPaintingEventArgs e)
        {
            if (!codeColor || e.RowIndex < 0 || e.ColumnIndex < 0 || showFormulas) return false;
            if (e.RowIndex == editR && e.ColumnIndex == editC) return false;
            string raw = sheet.Raw(e.RowIndex, e.ColumnIndex);
            if (raw == null || Sheet.IsFormula(raw)) return false;
            int lang = RowLang(e.RowIndex);
            if (lang == 0) return false;
            CellFmt cf = GetFmt(e.RowIndex, e.ColumnIndex);
            if (cf != null && cf.Fg != 0) return false;
            if (sheet.Eval(e.RowIndex, e.ColumnIndex) is double) return false;
            string text = (e.FormattedValue as string ?? "").Replace("\t", "    ");
            if (text.Length == 0) return false;
            if (text.Length > 2000) text = text.Substring(0, 2000);
            List<Seg> segs = new List<Seg>();
            Code.Tokenize(text, lang, segs);
            e.Paint(e.ClipBounds, DataGridViewPaintParts.All & ~DataGridViewPaintParts.ContentForeground);
            bool sel = (e.State & DataGridViewElementStates.Selected) != 0;
            Color def = sel ? e.CellStyle.SelectionForeColor : e.CellStyle.ForeColor;
            Font font = monoFont;
            if (cf != null && (cf.B || cf.I || cf.U))
            {
                int st = 64 | (cf.B ? 1 : 0) | (cf.I ? 2 : 0) | (cf.U ? 4 : 0);
                if (!fontCache.TryGetValue(st, out font)) { font = new Font(monoFont, (FontStyle)(st & 7)); fontCache[st] = font; }
            }
            Rectangle rc = e.CellBounds;
            Rectangle clip = Rectangle.Intersect(new Rectangle(rc.Left + 1, rc.Top, rc.Width - 3, rc.Height - 1), e.ClipBounds);
            if (clip.Width <= 0 || clip.Height <= 0) { e.Handled = true; return true; }
            Region old = e.Graphics.Clip;
            e.Graphics.SetClip(clip);
            TextFormatFlags fl = TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.PreserveGraphicsClipping;
            int x = rc.Left + (int)(3 * scale);
            foreach (Seg g in segs)
            {
                if (x > rc.Right) break;
                string t = text.Substring(g.S, g.L);
                Size sz = TextRenderer.MeasureText(e.Graphics, t, font, new Size(int.MaxValue, rc.Height), fl);
                TextRenderer.DrawText(e.Graphics, t, font, new Rectangle(x, rc.Top, sz.Width, rc.Height - 1), g.Kind == 0 ? def : (dark ? Code.DarkColors : Code.Colors)[g.Kind], fl);
                x += sz.Width;
            }
            e.Graphics.Clip = old;
            e.Handled = true;
            return true;
        }

        // ---- マクロ
        const string DefaultMacroJa =
            "' ゆうりちゃんエディタのマクロ (Excel VBA に近い書き方ができます)\r\n" +
            "' 実行: Sub の中にカーソルを置いて F5 / 表の画面では Alt+F8\r\n" +
            "' 使えるもの: Range(\"A1:B3\") Cells(行, 列) ActiveCell Selection\r\n" +
            "'   .Value .Formula .Text .Row .Column .Offset(行, 列) .End(xlUp) .ClearContents .Select\r\n" +
            "'   .Font.Bold / .Italic / .Underline / .Color   .Interior.Color   RGB(r, g, b)\r\n" +
            "'   .SetBorder(\"all\")  (all=格子 outline=外枠 thick=太い外枠 top bottom left right none=枠なし)\r\n" +
            "'   Rows.Count  LastRow(列)  InsertRows 行, 数  DeleteRows 行, 数  MsgBox  InputBox\r\n" +
            "\r\n" +
            "Sub サンプル_九九の表()\r\n" +
            "    For i = 1 To 9\r\n" +
            "        For j = 1 To 9\r\n" +
            "            Cells(i, j).Value = i * j\r\n" +
            "        Next\r\n" +
            "    Next\r\n" +
            "    Range(\"A1:I1\").Font.Bold = True\r\n" +
            "    Range(\"A1:I1\").Interior.Color = RGB(255, 245, 157)\r\n" +
            "    MsgBox \"九九の表を作りました\"\r\n" +
            "End Sub\r\n";
        const string DefaultMacroEn =
            "' Yuuri-chan Editor macros (written much like Excel VBA)\r\n" +
            "' Run: put the cursor inside a Sub and press F5 / Alt+F8 on the sheet\r\n" +
            "' Available: Range(\"A1:B3\") Cells(row, col) ActiveCell Selection\r\n" +
            "'   .Value .Formula .Text .Row .Column .Offset(rows, cols) .End(xlUp) .ClearContents .Select\r\n" +
            "'   .Font.Bold / .Italic / .Underline / .Color / .Name / .Size   .Interior.Color   RGB(r, g, b)\r\n" +
            "'   .SetBorder(\"all\")  (all outline thick top bottom left right none)\r\n" +
            "'   Rows.Count  LastRow(col)  InsertRows row, count  DeleteRows row, count  MsgBox  InputBox\r\n" +
            "\r\n" +
            "Sub Sample_TimesTable()\r\n" +
            "    For i = 1 To 9\r\n" +
            "        For j = 1 To 9\r\n" +
            "            Cells(i, j).Value = i * j\r\n" +
            "        Next\r\n" +
            "    Next\r\n" +
            "    Range(\"A1:I1\").Font.Bold = True\r\n" +
            "    Range(\"A1:I1\").Interior.Color = RGB(255, 245, 157)\r\n" +
            "    MsgBox \"Created a times table\"\r\n" +
            "End Sub\r\n";
        static string DefaultMacro { get { return L.En ? DefaultMacroEn : DefaultMacroJa; } }
        static readonly Regex SubRx = new Regex(@"^[ \t]*(?:Public[ \t]+|Private[ \t]+)?Sub[ \t]+(\w+)", RegexOptions.Multiline | RegexOptions.IgnoreCase);
        string MacroPath { get { return Path.Combine(Path.GetDirectoryName(Application.ExecutablePath), "YuuriEditor.macros.vb"); } }
        internal string LoadMacros()
        {
            if (macroText == null)
            {
                try { macroText = File.Exists(MacroPath) ? File.ReadAllText(MacroPath, Encoding.UTF8) : DefaultMacro; }
                catch (Exception) { macroText = DefaultMacro; }
            }
            return macroText;
        }
        internal void SaveMacros(string t)
        {
            macroText = t;
            try { File.WriteAllText(MacroPath, t, new UTF8Encoding(true)); }
            catch (Exception ex) { Msg(L.T("マクロを保存できませんでした: ") + ex.Message); }
        }
        internal static List<string> SubNames(string src)
        {
            List<string> l = new List<string>();
            foreach (Match m in SubRx.Matches(src)) l.Add(m.Groups[1].Value);
            return l;
        }
        internal static string SubAt(string src, int pos)
        {
            string name = null;
            foreach (Match m in SubRx.Matches(src)) { if (m.Index <= pos || name == null) name = m.Groups[1].Value; }
            return name;
        }
        // VBA 特有の書き方を VB.NET で通る形に直す (行数は変えない)
        static string Preprocess(string src)
        {
            RegexOptions o = RegexOptions.Multiline | RegexOptions.IgnoreCase;
            src = src.Replace("\r\n", "\n").Replace('\r', '\n');
            src = Regex.Replace(src, @"^([ \t]*)Set[ \t]+(?=[\w.]+[ \t]*=)", "$1", o);
            src = Regex.Replace(src, @"^([ \t]*)(MsgBox|InsertRows|DeleteRows|InsertColumns|DeleteColumns|Status)[ \t]+(?!\(|=)([^'\n]+?)[ \t]*$", "$1$2($3)", o);
            src = Regex.Replace(src, @"\bAs[ \t]+Variant\b", "As Object", o);
            src = Regex.Replace(src, @"\bAs[ \t]+Range\b", "As MacroRange", o);
            src = Regex.Replace(src, @"^([ \t]*)Wend\b", "$1End While", o);
            src = Regex.Replace(src, @"\.ClearContents[ \t]*$", ".ClearContents()", o);
            src = Regex.Replace(src, @"\.SetBorder[ \t]+(?!\()([^'\n]+?)[ \t]*$", ".SetBorder($1)", o);
            return src;
        }
        const int MacroHeadLines = 9;
        Type CompileMacros(string src, out string errors)
        {
            string code = "Option Strict Off\nOption Explicit Off\nOption Infer On\nImports System\nImports System.Collections.Generic\n" +
                "Imports Microsoft.VisualBasic\nImports YuuriEditor\nPublic Class UserMacro\nInherits MacroHost\n" + Preprocess(src) + "\nEnd Class\n";
            errors = null;
            using (Microsoft.VisualBasic.VBCodeProvider prov = new Microsoft.VisualBasic.VBCodeProvider())
            {
                System.CodeDom.Compiler.CompilerParameters cp = new System.CodeDom.Compiler.CompilerParameters();
                cp.GenerateInMemory = true; cp.GenerateExecutable = false; cp.TreatWarningsAsErrors = false;
                cp.ReferencedAssemblies.Add("System.dll"); cp.ReferencedAssemblies.Add("System.Core.dll");
                cp.ReferencedAssemblies.Add("Microsoft.VisualBasic.dll");
                cp.ReferencedAssemblies.Add(Assembly.GetExecutingAssembly().Location);
                System.CodeDom.Compiler.CompilerResults res = prov.CompileAssemblyFromSource(cp, code);
                StringBuilder sb = new StringBuilder();
                foreach (System.CodeDom.Compiler.CompilerError ce in res.Errors)
                    if (!ce.IsWarning) sb.AppendLine((L.En ? "Line " + (ce.Line - MacroHeadLines) + ": " : (ce.Line - MacroHeadLines) + " 行目: ") + ce.ErrorText);
                if (sb.Length > 0) { errors = sb.ToString(); return null; }
                return res.CompiledAssembly.GetType("UserMacro");
            }
        }
        internal bool RunMacro(string src, string name, out string error)
        {
            error = null;
            grid.EndEdit();
            if (recording) { error = L.T("マクロの記録中は実行できません"); return false; }
            Type t;
            Cursor = Cursors.WaitCursor;
            try { t = CompileMacros(src, out error); }
            catch (Exception ex) { error = L.T("マクロをコンパイルできませんでした: ") + ex.Message; t = null; }
            finally { Cursor = Cursors.Default; }
            if (t == null) return false;
            MethodInfo mi = t.GetMethod(name, BindingFlags.Public | BindingFlags.Instance | BindingFlags.IgnoreCase, null, Type.EmptyTypes, null);
            if (mi == null) { error = L.T("マクロ「") + name + L.T("」が見つかりません (引数のない Sub にしてください)"); return false; }
            MacroHost h = (MacroHost)Activator.CreateInstance(t);
            h.F = this;
            Dictionary<long, string> snapC = new Dictionary<long, string>(sheet.Cells);
            Dictionary<long, CellFmt> snapF = new Dictionary<long, CellFmt>(fmts);
            macroRunning = true;
            try { mi.Invoke(h, null); }
            catch (TargetInvocationException ex) { error = L.T("実行時エラー: ") + (ex.InnerException ?? ex).Message; }
            finally { macroRunning = false; }
            UndoItem u = new UndoItem();
            u.Before = snapC; u.After = new Dictionary<long, string>(sheet.Cells);
            u.FBefore = snapF; u.FAfter = new Dictionary<long, CellFmt>(fmts);
            undo.Push(u); redo.Clear();
            sheet.Invalidate();
            Touch();
            if (error == null) Msg(L.T("マクロ「") + name + L.T("」を実行しました (Ctrl+Z でまとめて元に戻せます)"));
            return error == null;
        }
        internal void MacroSet(int r, int c, string v)
        {
            if (string.IsNullOrEmpty(v)) sheet.Cells.Remove(Sheet.Key(r, c)); else sheet.Cells[Sheet.Key(r, c)] = v;
            sheet.Invalidate();
        }
        static string VbStr(string s) { return "\"" + s.Replace("\"", "\"\"").Replace("\r", "").Replace("\n", "\" & vbLf & \"") + "\""; }
        static string VbRgb(int argb) { return "RGB(" + ((argb >> 16) & 255) + ", " + ((argb >> 8) & 255) + ", " + (argb & 255) + ")"; }
        void RecordChanges(List<Change> ch)
        {
            if (macroRunning) return;
            foreach (Change x in ch)
            {
                string a = "Range(\"" + Sheet.ColName(x.C) + (x.R + 1) + "\")";
                double d;
                if (string.IsNullOrEmpty(x.New)) recLines.Add(a + ".ClearContents()");
                else if (Sheet.IsFormula(x.New)) recLines.Add(a + ".Formula = " + VbStr(x.New));
                else if (Sheet.TryNum(x.New, out d) && Sheet.FormatNum(d) == x.New) recLines.Add(a + ".Value = " + x.New);
                else recLines.Add(a + ".Value = " + VbStr(x.New));
            }
        }
        void RecordFormat(int what, int color, bool on, int r1, int c1, int r2, int c2)
        {
            if (macroRunning) return;
            string a = "Range(\"" + Sheet.ColName(c1) + (r1 + 1) + (r1 == r2 && c1 == c2 ? "" : ":" + Sheet.ColName(c2) + (r2 + 1)) + "\")";
            string tf = on ? "True" : "False";
            switch (what)
            {
                case 0: recLines.Add(a + ".Font.Bold = " + tf); break;
                case 1: recLines.Add(a + ".Font.Italic = " + tf); break;
                case 2: recLines.Add(a + ".Font.Underline = " + tf); break;
                case 3: recLines.Add(a + (color == 0 ? ".Font.Color = vbBlack" : ".Font.Color = " + VbRgb(color))); break;
                case 4: recLines.Add(a + (color == 0 ? ".Interior.Clear()" : ".Interior.Color = " + VbRgb(color))); break;
                default: recLines.Add(a + ".ClearFormats()"); break;
            }
        }
        void ToggleRecord()
        {
            grid.EndEdit();
            if (!recording)
            {
                recording = true; recLines.Clear();
                Msg(L.T("マクロの記録を開始しました。終了するには マクロ → マクロの記録 開始/終了 をもう一度選びます"));
            }
            else
            {
                recording = false;
                if (recLines.Count == 0) Msg(L.T("記録された操作はありませんでした"));
                else
                {
                    string text = LoadMacros();
                    List<string> names = SubNames(text);
                    int n = 1;
                    while (names.Exists(delegate(string x) { return string.Equals(x, "Macro" + n, StringComparison.OrdinalIgnoreCase); })) n++;
                    StringBuilder sb = new StringBuilder(text.TrimEnd());
                    if (sb.Length > 0) sb.Append("\r\n\r\n");
                    sb.Append("Sub Macro" + n + "()\r\n");
                    foreach (string l in recLines) sb.Append("    ").Append(l).Append("\r\n");
                    sb.Append("End Sub\r\n");
                    SaveMacros(sb.ToString());
                    if (macroForm != null && !macroForm.IsDisposed) macroForm.SetText(macroText);
                    Msg(L.T("「Macro") + n + L.T("」として記録しました (") + recLines.Count + L.T(" 操作)。Alt+F8 で実行、Alt+F11 で編集できます"));
                }
            }
            miRec.Checked = recording;
            UpdateTitle();
        }
        void ShowMacroEditor()
        {
            grid.EndEdit();
            if (macroForm == null || macroForm.IsDisposed) macroForm = new MacroForm(this, scale);
            if (!macroForm.Visible) { macroForm.SetText(LoadMacros()); macroForm.Show(this); }
            macroForm.Activate();
        }
        void ShowRunMacro()
        {
            grid.EndEdit();
            string src = macroForm != null && !macroForm.IsDisposed && macroForm.Visible ? macroForm.CodeText : LoadMacros();
            List<string> names = SubNames(src);
            if (names.Count == 0) { MessageBox.Show(this, L.T("実行できるマクロがありません。\nマクロ → マクロの編集 で Sub を書くか、マクロの記録を使ってください。"), App, MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
            using (Form d = new Form())
            {
                d.Text = L.T("マクロの実行"); d.Font = Font; d.FormBorderStyle = FormBorderStyle.FixedDialog; d.MinimizeBox = false; d.MaximizeBox = false;
                d.StartPosition = FormStartPosition.CenterParent; d.ClientSize = new Size((int)(340 * scale), (int)(300 * scale)); d.ShowInTaskbar = false;
                ListBox lb = new ListBox(); lb.Dock = DockStyle.Fill; lb.IntegralHeight = false;
                foreach (string nm in names) lb.Items.Add(nm);
                lb.SelectedIndex = 0;
                FlowLayoutPanel fl = new FlowLayoutPanel(); fl.Dock = DockStyle.Bottom; fl.FlowDirection = FlowDirection.RightToLeft; fl.AutoSize = true; fl.Padding = new Padding(6);
                Button bc = new Button(); bc.Text = L.T("キャンセル"); bc.AutoSize = true; bc.DialogResult = DialogResult.Cancel;
                Button be = new Button(); be.Text = L.T("編集"); be.AutoSize = true; be.DialogResult = DialogResult.Retry;
                Button br = new Button(); br.Text = L.T("実行"); br.AutoSize = true; br.DialogResult = DialogResult.OK;
                fl.Controls.Add(bc); fl.Controls.Add(be); fl.Controls.Add(br);
                d.Controls.Add(lb); d.Controls.Add(fl);
                d.AcceptButton = br; d.CancelButton = bc;
                lb.DoubleClick += delegate { d.DialogResult = DialogResult.OK; };
                DialogResult res = d.ShowDialog(this);
                if (res == DialogResult.Retry) { ShowMacroEditor(); return; }
                if (res != DialogResult.OK || lb.SelectedItem == null) return;
                string err;
                if (!RunMacro(src, (string)lb.SelectedItem, out err))
                    MessageBox.Show(this, err, App + L.T(" - マクロ"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // ---- 検索と置換
        void ShowFind()
        {
            grid.EndEdit();
            if (findForm == null || findForm.IsDisposed) findForm = new FindForm(this, scale);
            if (!findForm.Visible)
            {
                findForm.Location = new Point(Right - findForm.Width - (int)(40 * scale), Top + (int)(110 * scale));
                findForm.Show(this);
            }
            findForm.Activate(); findForm.FocusQuery();
        }
        bool Hit(int r, int c, string q, StringComparison cmp)
        {
            string raw = sheet.Raw(r, c);
            if (raw == null) return false;
            return raw.IndexOf(q, cmp) >= 0 || sheet.Display(r, c).IndexOf(q, cmp) >= 0;
        }
        // 直前に検索した文字列で、次 (下) または前 (上) を探す。まだ検索していなければ検索画面を開く
        void FindAgain(bool forward)
        {
            if (string.IsNullOrEmpty(lastFind)) { ShowFind(); return; }
            grid.EndEdit();
            if (forward) FindNext(lastFind, lastFindCs); else FindPrev(lastFind, lastFindCs);
        }
        public bool FindPrev(string q, bool cs)
        {
            if (string.IsNullOrEmpty(q) || grid.CurrentCell == null) return false;
            lastFind = q; lastFindCs = cs;
            StringComparison cmp = cs ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            List<long> keys = new List<long>(sheet.Cells.Keys);
            keys.Sort();
            long cur = Sheet.Key(grid.CurrentCell.RowIndex, grid.CurrentCell.ColumnIndex);
            long found = -1; bool wrapped = false;
            for (int i = keys.Count - 1; i >= 0; i--) if (keys[i] < cur && Hit(Sheet.KeyR(keys[i]), Sheet.KeyC(keys[i]), q, cmp)) { found = keys[i]; break; }
            if (found < 0) for (int i = keys.Count - 1; i >= 0; i--) if (keys[i] >= cur && Hit(Sheet.KeyR(keys[i]), Sheet.KeyC(keys[i]), q, cmp)) { found = keys[i]; wrapped = true; break; }
            if (found < 0 || Sheet.KeyR(found) >= rows || Sheet.KeyC(found) >= cols) { Msg(L.T("「") + q + L.T("」は見つかりません")); return false; }
            grid.ClearSelection();
            grid.CurrentCell = Cell(Sheet.KeyC(found), Sheet.KeyR(found));
            Msg(wrapped ? L.T("末尾に戻って検索しました") : "");
            return true;
        }
        public bool FindNext(string q, bool cs)
        {
            if (string.IsNullOrEmpty(q) || grid.CurrentCell == null) return false;
            lastFind = q; lastFindCs = cs;
            StringComparison cmp = cs ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            List<long> keys = new List<long>(sheet.Cells.Keys);
            keys.Sort();
            long cur = Sheet.Key(grid.CurrentCell.RowIndex, grid.CurrentCell.ColumnIndex);
            long found = -1;
            foreach (long k in keys) if (k > cur && Hit(Sheet.KeyR(k), Sheet.KeyC(k), q, cmp)) { found = k; break; }
            bool wrapped = false;
            if (found < 0) foreach (long k in keys) if (k <= cur && Hit(Sheet.KeyR(k), Sheet.KeyC(k), q, cmp)) { found = k; wrapped = true; break; }
            if (found < 0 || Sheet.KeyR(found) >= rows || Sheet.KeyC(found) >= cols) { Msg(L.T("「") + q + L.T("」は見つかりません")); return false; }
            grid.ClearSelection();
            grid.CurrentCell = Cell(Sheet.KeyC(found), Sheet.KeyR(found));
            Msg(wrapped ? L.T("先頭に戻って検索しました") : "");
            return true;
        }
        static string ReplaceIn(string raw, string q, string rep, bool cs)
        {
            if (cs) return raw.Replace(q, rep);
            return Regex.Replace(raw, Regex.Escape(q), rep.Replace("$", "$$"), RegexOptions.IgnoreCase);
        }
        public void ReplaceOne(string q, string rep, bool cs)
        {
            if (string.IsNullOrEmpty(q) || grid.CurrentCell == null) return;
            int r = grid.CurrentCell.RowIndex, c = grid.CurrentCell.ColumnIndex;
            string raw = sheet.Raw(r, c);
            if (raw != null && raw.IndexOf(q, cs ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase) >= 0)
                SetCell(r, c, ReplaceIn(raw, q, rep, cs));
            FindNext(q, cs);
        }
        public void ReplaceAll(string q, string rep, bool cs)
        {
            if (string.IsNullOrEmpty(q)) return;
            StringComparison cmp = cs ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            List<Change> ch = new List<Change>();
            foreach (KeyValuePair<long, string> kv in sheet.Cells)
                if (kv.Value.IndexOf(q, cmp) >= 0) AddChange(ch, Sheet.KeyR(kv.Key), Sheet.KeyC(kv.Key), ReplaceIn(kv.Value, q, rep, cs));
            int n = ch.Count;
            Apply(ch);
            Msg(n > 0 ? n + L.T(" 個のセルを置換しました") : L.T("「") + q + L.T("」は見つかりません"));
        }

        // ---- ファイル
        bool ConfirmDiscard()
        {
            grid.EndEdit();
            if (!modified) return true;
            DialogResult r = MessageBox.Show(this, (path == null ? L.T("無題") : Path.GetFileName(path)) + L.T(" への変更を保存しますか?"), App,
                MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
            if (r == DialogResult.Cancel) return false;
            if (r == DialogResult.Yes) return Save(false);
            return true;
        }
        void ResetDoc()
        {
            undo.Clear(); redo.Clear(); UpdateUndoButtons(); clipText = null; modified = false; langCache.Clear(); bigSel = false;
            sheet.Invalidate(); BuildGrid(); UpdateTitle(); grid.Invalidate(); UpdateStatus();
            ResetColumnWidths();
            if (grid.RowCount > 0 && grid.ColumnCount > 0)
            {
                grid.ClearSelection(); grid.CurrentCell = Cell(0, 0);
                try { grid.FirstDisplayedScrollingRowIndex = miFreeze != null && miFreeze.Checked && grid.RowCount > 1 ? 1 : 0; grid.FirstDisplayedScrollingColumnIndex = 0; } catch (Exception) { }
            }
            AutoFitCode();
        }
        void NewDoc()
        {
            LeaveDb();
            sheet.Cells = new Dictionary<long, string>();
            fmts = new Dictionary<long, CellFmt>();
            path = null; enc = new UTF8Encoding(true); delim = ','; rows = defRows; cols = defCols; plain = false; plainEol = "\r\n"; plainEndNl = true;
            // 新規作成では、表示倍率・先頭行の固定・数式表示も初期状態に戻す
            showFormulas = false;
            if (miFreeze != null && miFreeze.Checked) { miFreeze.Checked = false; ApplyFreeze(); }
            if (zoom != 100) SetZoom(100);
            ResetDoc(); Msg("");
        }
        void OpenDialog()
        {
            if (!ConfirmDiscard()) return;
            using (OpenFileDialog d = new OpenFileDialog())
            {
                d.Filter = L.T("表 / コード / テキスト / データベース|*.csv;*.tsv;*.tab;*.txt;*.xlsx;*.xlsm;*.db;*.sqlite;*.sqlite3;*.db3;*.html;*.htm;*.py;*.c;*.h;*.cpp;*.js;*.css|データベース (*.db;*.sqlite;*.sqlite3;*.db3)|*.db;*.sqlite;*.sqlite3;*.db3|Excel ブック (*.xlsx)|*.xlsx;*.xlsm|すべてのファイル|*.*");
                if (d.ShowDialog(this) == DialogResult.OK) OpenFile(d.FileName);
            }
        }
        public void OpenFile(string file)
        {
            try
            {
                string ext0 = Path.GetExtension(file).ToLowerInvariant();
                if (ext0 == ".xls")
                {
                    MessageBox.Show(this, L.T("古い Excel 形式 (.xls) は開けません。\nExcel で .xlsx 形式に保存し直してから開いてください。"), App, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                if (IsSqliteFile(file))
                {
                    string pick = null;
                    if (!testMode && !Automated)
                    {
                        bool cancelled;
                        pick = PickTable(file, null, out cancelled);
                        if (cancelled) return;
                    }
                    OpenDb(file, pick);
                    return;
                }
                if (DbExts.Contains(ext0))
                {
                    DbAlert(L.T("SQLite のデータベースではないため開けません。"), true);
                    return;
                }
                if (IsXlsx(file)) { OpenXlsx(file); return; }
                byte[] b = File.ReadAllBytes(file);
                int skip; Encoding en = Csv.Detect(b, out skip);
                string text = en.GetString(b, skip, b.Length - skip);
                string ext = Path.GetExtension(file).ToLowerInvariant();
                char dl = ',';
                if (ext == ".tsv" || ext == ".tab") dl = '\t';
                else
                {
                    int nl = text.IndexOf('\n');
                    string first = nl < 0 ? text : text.Substring(0, nl);
                    if (first.Split('\t').Length > first.Split(',').Length) dl = '\t';
                }
                bool pl = IsCodeFile(ext, text);
                string pe = "\r\n"; bool pn = true;
                List<string[]> data = pl ? PlainLines(text, out pe, out pn) : Csv.Parse(text, dl);
                Dictionary<long, string> cells = new Dictionary<long, string>();
                int maxW = 0;
                for (int r = 0; r < data.Count; r++)
                {
                    string[] row = data[r];
                    if (row.Length > maxW) maxW = row.Length;
                    for (int c = 0; c < row.Length && c < MaxCols; c++) if (row[c].Length > 0) cells[Sheet.Key(r, c)] = row[c];
                }
                // 行数の上限を超えるファイルは、切り捨てずに確認する
                int nc = Math.Max(defCols, Math.Min(MaxCols, maxW)), nr = defRows;
                if (data.Count > defRows) { if (!AskOverLimit(file, data.Count)) return; nr = data.Count; }
                sheet.Cells = cells;
                fmts = LoadFmt(file);
                rows = nr; cols = nc;
                LeaveDb();
                path = file; enc = en; delim = dl; plain = pl; plainEol = pe; plainEndNl = pn;
                ResetDoc();
                Msg(Path.GetFileName(file) + L.T(" を開きました (") + EncName(en) + ", " + data.Count + L.T(" 行") + (pl ? L.T(", コードとして A 列に表示") : "") + ")" + (maxW > MaxCols ? " ※" + MaxCols + L.T(" 列を超える部分は読み込んでいません") : ""));
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, L.T("ファイルを開けませんでした。\n") + ex.Message, App, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
        static string EncName(Encoding e)
        {
            if (e.CodePage == 932) return "Shift_JIS";
            if (e.CodePage == 65001) return e.GetPreamble().Length > 0 ? L.T("UTF-8 BOM付き") : "UTF-8";
            return e.WebName.ToUpperInvariant();
        }
        public string Serialize(char dl)
        {
            int ur, uc; sheet.Used(out ur, out uc);
            StringBuilder sb = new StringBuilder();
            for (int r = 0; r <= ur; r++)
            {
                int last = -1;
                for (int c = uc; c >= 0; c--) if (sheet.Raw(r, c) != null) { last = c; break; }
                for (int c = 0; c <= last; c++)
                {
                    if (c > 0) sb.Append(dl);
                    sb.Append(Csv.Quote(sheet.Raw(r, c) ?? "", dl));
                }
                sb.Append("\r\n");
            }
            return sb.ToString();
        }
        // 書式は CSV に入らないので、隣の「ファイル名.fmt」に保存する
        void SaveFmt(string file)
        {
            string f = file + ".fmt";
            if (fmts.Count == 0) { if (File.Exists(f)) File.Delete(f); return; }
            StringBuilder sb = new StringBuilder("YuuriEditor-format 1\r\n");
            List<long> keys = new List<long>(fmts.Keys); keys.Sort();
            foreach (long k in keys)
            {
                CellFmt x = fmts[k];
                sb.Append(Sheet.ColName(Sheet.KeyC(k))).Append(Sheet.KeyR(k) + 1).Append('\t')
                  .Append(x.B ? "B" : "").Append(x.I ? "I" : "").Append(x.U ? "U" : "").Append('\t')
                  .Append(x.Fg == 0 ? "" : (x.Fg & 0xFFFFFF).ToString("X6")).Append('\t')
                  .Append(x.Bg == 0 ? "" : (x.Bg & 0xFFFFFF).ToString("X6")).Append('\t')
                  .Append(x.Bd == 0 ? "" : x.Bd.ToString()).Append('\t')
                  .Append(x.Fn ?? "").Append('\t')
                  .Append(x.Sz == 0 ? "" : x.Sz.ToString(CultureInfo.InvariantCulture)).Append("\r\n");
            }
            File.WriteAllText(f, sb.ToString(), new UTF8Encoding(false));
        }
        static Dictionary<long, CellFmt> LoadFmt(string file)
        {
            Dictionary<long, CellFmt> d = new Dictionary<long, CellFmt>();
            string f = file + ".fmt";
            try
            {
                if (!File.Exists(f)) return d;
                foreach (string line in File.ReadAllLines(f, Encoding.UTF8))
                {
                    string[] p = line.Split('\t');
                    int r, c; bool a, b;
                    if (p.Length < 4 || !Refs.TryParse(p[0], out r, out c, out a, out b)) continue;
                    CellFmt x = new CellFmt();
                    x.B = p[1].IndexOf('B') >= 0; x.I = p[1].IndexOf('I') >= 0; x.U = p[1].IndexOf('U') >= 0;
                    if (p[2].Length > 0) x.Fg = int.Parse(p[2], NumberStyles.HexNumber) | unchecked((int)0xFF000000);
                    if (p[3].Length > 0) x.Bg = int.Parse(p[3], NumberStyles.HexNumber) | unchecked((int)0xFF000000);
                    if (p.Length > 4 && p[4].Length > 0) x.Bd = int.Parse(p[4]) & 255;
                    if (p.Length > 5 && p[5].Length > 0) x.Fn = p[5];
                    if (p.Length > 6 && p[6].Length > 0) x.Sz = Math.Max(1f, Math.Min(400f, float.Parse(p[6], CultureInfo.InvariantCulture)));
                    if (!x.IsEmpty) d[Sheet.Key(r, c)] = x;
                }
            }
            catch (Exception) { }
            return d;
        }
        bool Save(bool saveAs)
        {
            grid.EndEdit();
            if (dbPath != null && !saveAs) return SaveDb();
            string file = path; Encoding en = enc; char dl = delim; bool pl = plain;
            if (saveAs || file == null)
            {
                using (SaveFileDialog d = new SaveFileDialog())
                {
                    d.Filter = L.T("CSV UTF-8 BOM付き (*.csv)|*.csv|CSV Shift_JIS (*.csv)|*.csv|TSV タブ区切り UTF-8 (*.tsv)|*.tsv|コード / テキスト そのまま (*.*)|*.*|Excel ブック (*.xlsx)|*.xlsx");
                    bool asCode = plain || (path == null && DocIsCode());
                    d.FilterIndex = IsXlsx(path) ? 5 : asCode ? 4 : delim == '\t' ? 3 : enc.CodePage == 932 ? 2 : 1;
                    d.FileName = dbPath != null ? dbTable + ".csv" : path == null ? (asCode ? L.T("無題.txt") : L.T("無題.csv")) : Path.GetFileName(path);
                    if (path != null) d.InitialDirectory = Path.GetDirectoryName(path);
                    if (d.ShowDialog(this) != DialogResult.OK) return false;
                    file = d.FileName;
                    if (File.Exists(file) && IsSqliteFile(file))
                    {
                        DbAlert(L.T("データベース (.db) のファイルを、CSV などで上書きすることはできません。\n別の名前で保存してください。"), true);
                        return false;
                    }
                    if (d.FilterIndex == 5 && !IsXlsx(file)) file = Path.ChangeExtension(file, ".xlsx");
                    pl = d.FilterIndex == 4;
                    if (pl) { if (!plain) en = new UTF8Encoding(false); }
                    else if (d.FilterIndex == 2) { en = Encoding.GetEncoding(932); dl = ','; }
                    else if (d.FilterIndex == 3) { en = new UTF8Encoding(false); dl = '\t'; }
                    else { en = new UTF8Encoding(true); dl = ','; }
                }
            }
            if (IsXlsx(file))
            {
                if (file.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase)) file = Path.ChangeExtension(file, ".xlsx");
                try { SaveXlsx(file); }
                catch (Exception ex)
                {
                    MessageBox.Show(this, L.T("Excel 形式で保存できませんでした。\n") + ex.Message, App, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return false;
                }
                LeaveDb();
                path = file; plain = false; modified = false;
                UpdateTitle();
                Msg(Path.GetFileName(file) + L.T(" を Excel 形式で保存しました (色・罫線・フォント・数式も含みます)"));
                return true;
            }
            try { File.WriteAllText(file, pl ? SerializePlain() : Serialize(dl), en); }
            catch (Exception ex)
            {
                MessageBox.Show(this, L.T("保存できませんでした。\n") + ex.Message, App, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }
            try { SaveFmt(file); }
            catch (Exception ex) { MessageBox.Show(this, L.T("書式ファイルを保存できませんでした。\n") + ex.Message, App, MessageBoxButtons.OK, MessageBoxIcon.Warning); }
            LeaveDb();
            path = file; enc = en; delim = dl; plain = pl; modified = false;
            UpdateTitle();
            Msg(Path.GetFileName(file) + L.T(" を保存しました (") + EncName(en) + ")");
            return true;
        }
    }

    // ---------------------------------------------------------------- コードの色分け
    struct Seg { public int S, L, Kind; }
    static class Code
    {
        // Kind: 0=通常 1=キーワード 2=文字列 3=コメント 4=数値 5=タグ名 6=属性名 7=プリプロセッサ
        public static readonly Color[] Colors = {
            Color.Black, Color.FromArgb(0, 0, 205), Color.FromArgb(163, 21, 21), Color.FromArgb(0, 128, 0),
            Color.FromArgb(9, 134, 88), Color.FromArgb(128, 0, 0), Color.FromArgb(220, 0, 0), Color.FromArgb(128, 0, 128) };
        public static readonly Color[] DarkColors = {
            Color.Gainsboro, Color.FromArgb(86, 156, 214), Color.FromArgb(206, 145, 120), Color.FromArgb(106, 153, 85),
            Color.FromArgb(181, 206, 168), Color.FromArgb(78, 201, 176), Color.FromArgb(156, 220, 254), Color.FromArgb(197, 134, 192) };
        static readonly Regex CPre = new Regex(@"^\s*#\s*(include|define|ifdef|ifndef|endif|pragma|undef)\b");
        static readonly Regex Html = new Regex(@"<!--|<!DOCTYPE|</?[A-Za-z][\w-]*(\s+[^<>]*)?/?>", RegexOptions.IgnoreCase);
        static readonly Regex Py = new Regex(@"^\s*(def|class)\s+\w+.*:\s*(#.*)?$|^\s*(import\s+[\w.]+|from\s+[\w.]+\s+import\b)|^\s*(if|elif|for|while|with|try|except|else|finally)\b[^;{}]*:\s*(#.*)?$|\bprint\s*\(");
        static readonly Regex C = new Regex(@"\b(printf|scanf|malloc|sizeof)\s*\(|^\s*((unsigned|signed|static|const|extern)\s+)*(int|void|char|float|double|long|short|bool|size_t)\s*\**\s*\w+\s*(\(|=|;|\[|,)|^\s*(struct|typedef|enum|union)\s+\w+|^\s*(if|for|while|switch)\s*\(.*\)\s*\{?\s*$|^\s*(//|/\*)");
        static readonly HashSet<string> CKw = new HashSet<string>(("auto break case char const continue default do double else enum extern float for goto if inline int long " +
            "register return short signed sizeof static struct switch typedef union unsigned void volatile while bool true false NULL size_t").Split(' '));
        static readonly HashSet<string> PyKw = new HashSet<string>(("False None True and as assert async await break class continue def del elif else except finally for from " +
            "global if import in is lambda nonlocal not or pass raise return try while with yield").Split(' '));

        // C# らしい行: using / namespace / アクセス修飾子 / var / ラムダ / ジェネリクスの宣言 など
        // (List<string> を HTML のタグと見間違えないよう、HTML より先に調べる)
        static readonly Regex Cs = new Regex(@"^\s*using\s+(static\s+)?[\w.]+\s*(=\s*[\w.<>]+\s*)?;|^\s*namespace\s+[\w.]+|^\s*(\[[\w.]+(\(.*\))?\]\s*)*(public|private|protected|internal)\b|\bConsole\.\w+|\bvar\s+\w+\s*=|^\s*(string|bool|object|decimal)\s+\w+\s*[=;]|^\s*[\w.]+<[\w\s,<>\[\]?]+>\s+\w+\s*[=;(]|\bnew\s+[\w.]+<[^>]*>\s*[\(\[{]|\$""|\)\s*=>|\bforeach\s*\(");
        static readonly HashSet<string> CsKw = new HashSet<string>(("abstract as base bool break byte case catch char checked class const continue decimal default delegate do double else enum event explicit extern false finally fixed float for foreach goto if implicit in int interface internal is lock long namespace new null object operator out override params private protected public readonly ref return sbyte sealed short sizeof stackalloc static string struct switch this throw true try typeof uint ulong unchecked unsafe ushort using virtual void volatile while " +
            "var async await get set value yield partial where dynamic nameof record init").Split(' '));
        public static int Detect(string t)
        {
            if (t.Length > 4000) t = t.Substring(0, 4000);
            if (CPre.IsMatch(t)) return 2;
            if (Cs.IsMatch(t)) return 4;
            if (Html.IsMatch(t)) return 1;
            if (Py.IsMatch(t)) return 3;
            if (C.IsMatch(t)) return 2;
            return 0;
        }
        static void Add(List<Seg> o, int s, int l, int kind)
        {
            if (l <= 0) return;
            if (o.Count > 0)
            {
                Seg p = o[o.Count - 1];
                if (p.Kind == kind && p.S + p.L == s) { p.L += l; o[o.Count - 1] = p; return; }
            }
            Seg g = new Seg(); g.S = s; g.L = l; g.Kind = kind;
            o.Add(g);
        }
        public static void Tokenize(string t, int lang, List<Seg> o)
        {
            if (lang == 1) TokHtml(t, o); else TokCode(t, lang != 3, lang == 4 ? CsKw : lang == 2 ? CKw : PyKw, o);
        }
        static bool IsName(char ch) { return char.IsLetterOrDigit(ch) || ch == '-' || ch == ':' || ch == '_'; }
        static void TokHtml(string t, List<Seg> o)
        {
            int i = 0, n = t.Length;
            while (i < n)
            {
                if (string.CompareOrdinal(t, i, "<!--", 0, 4) == 0)
                {
                    int e = t.IndexOf("-->", i + 4, StringComparison.Ordinal);
                    e = e < 0 ? n : e + 3;
                    Add(o, i, e - i, 3); i = e;
                }
                else if (t[i] == '<' && i + 1 < n && (char.IsLetter(t[i + 1]) || t[i + 1] == '/' || t[i + 1] == '!'))
                {
                    int j = i + 1;
                    if (t[j] == '/' || t[j] == '!') j++;
                    Add(o, i, j - i, 1);
                    int st = j;
                    while (j < n && IsName(t[j])) j++;
                    Add(o, st, j - st, 5);
                    while (j < n && t[j] != '>')
                    {
                        if (t[j] == '"' || t[j] == '\'')
                        {
                            char q = t[j]; st = j; j++;
                            while (j < n && t[j] != q) j++;
                            j = Math.Min(n, j + 1);
                            Add(o, st, j - st, 2);
                        }
                        else if (char.IsLetter(t[j])) { st = j; while (j < n && IsName(t[j])) j++; Add(o, st, j - st, 6); }
                        else if (t[j] == '/') { Add(o, j, 1, 1); j++; }
                        else { Add(o, j, 1, 0); j++; }
                    }
                    if (j < n) { Add(o, j, 1, 1); j++; }
                    i = j;
                }
                else if (t[i] == '&')
                {
                    int e = t.IndexOf(';', i);
                    if (e > 0 && e - i <= 9) { Add(o, i, e - i + 1, 4); i = e + 1; }
                    else { Add(o, i, 1, 0); i++; }
                }
                else { Add(o, i, 1, 0); i++; }
            }
        }
        static void TokCode(string t, bool c, HashSet<string> kw, List<Seg> o)
        {
            int i = 0, n = t.Length;
            bool inc = false;
            if (c)
            {
                int j = 0;
                while (j < n && char.IsWhiteSpace(t[j])) j++;
                if (j < n && t[j] == '#')
                {
                    int k = j + 1;
                    while (k < n && t[k] == ' ') k++;
                    int w = k;
                    while (k < n && char.IsLetter(t[k])) k++;
                    inc = t.Substring(w, k - w) == "include";
                    Add(o, 0, j, 0); Add(o, j, k - j, 7);
                    i = k;
                }
            }
            while (i < n)
            {
                char ch = t[i]; int st = i;
                if (c && ch == '/' && i + 1 < n && t[i + 1] == '/') { Add(o, i, n - i, 3); return; }
                if (c && ch == '/' && i + 1 < n && t[i + 1] == '*')
                {
                    int e = t.IndexOf("*/", i + 2, StringComparison.Ordinal);
                    e = e < 0 ? n : e + 2;
                    Add(o, i, e - i, 3); i = e; continue;
                }
                if (!c && ch == '#') { Add(o, i, n - i, 3); return; }
                if (inc && ch == '<')
                {
                    int e = t.IndexOf('>', i);
                    e = e < 0 ? n : e + 1;
                    Add(o, i, e - i, 2); i = e; continue;
                }
                if (ch == '"' || ch == '\'')
                {
                    i++;
                    while (i < n && t[i] != ch) { if (t[i] == '\\') i++; i++; }
                    i = Math.Min(n, i + 1);
                    Add(o, st, i - st, 2); continue;
                }
                if (char.IsDigit(ch))
                {
                    while (i < n && (char.IsLetterOrDigit(t[i]) || t[i] == '.')) i++;
                    Add(o, st, i - st, 4); continue;
                }
                if (char.IsLetter(ch) || ch == '_')
                {
                    while (i < n && (char.IsLetterOrDigit(t[i]) || t[i] == '_')) i++;
                    Add(o, st, i - st, kw.Contains(t.Substring(st, i - st)) ? 1 : 0); continue;
                }
                i++; Add(o, st, 1, 0);
            }
        }
    }

    // ---------------------------------------------------------------- マクロから見えるオブジェクト (VBA 風)
    public class MacroAxis { internal int N; public int Count { get { return N; } } }
    public class MacroFont
    {
        internal MacroRange R;
        public bool Bold { get { return R.First().B; } set { R.Mod(delegate(CellFmt f) { f.B = value; }); } }
        public bool Italic { get { return R.First().I; } set { R.Mod(delegate(CellFmt f) { f.I = value; }); } }
        public bool Underline { get { return R.First().U; } set { R.Mod(delegate(CellFmt f) { f.U = value; }); } }
        public string Name { get { return R.First().Fn ?? "Meiryo UI"; } set { string v = string.IsNullOrEmpty(value) || value == "Meiryo UI" ? null : value; R.Mod(delegate(CellFmt f) { f.Fn = v; }); } }
        public double Size { get { float z = R.First().Sz; return z > 0 ? z : 10; } set { float v = value == 10 ? 0f : (float)Math.Max(1, Math.Min(400, value)); R.Mod(delegate(CellFmt f) { f.Sz = v; }); } }
        public int Color { get { return MacroHost.FromArgb(R.First().Fg); } set { int a = MacroHost.ToArgb(value); R.Mod(delegate(CellFmt f) { f.Fg = a; }); } }
    }
    public class MacroInterior
    {
        internal MacroRange R;
        public int Color { get { int a = R.First().Bg; return a == 0 ? 16777215 : MacroHost.FromArgb(a); } set { int a = MacroHost.ToArgb(value); R.Mod(delegate(CellFmt f) { f.Bg = a; }); } }
        public void Clear() { R.Mod(delegate(CellFmt f) { f.Bg = 0; }); }
    }
    delegate void FmtFn(CellFmt f);
    public class MacroRange : System.Collections.IEnumerable
    {
        internal MainForm F; internal int R1, C1, R2, C2;
        internal MacroRange(MainForm f, int r1, int c1, int r2, int c2)
        {
            F = f; R1 = Math.Min(r1, r2); R2 = Math.Max(r1, r2); C1 = Math.Min(c1, c2); C2 = Math.Max(c1, c2);
            if (R1 < 0 || C1 < 0 || R2 >= f.rows || C2 >= f.cols)
                throw new ArgumentException(L.T("セル範囲がシートの外です (") + f.rows + L.T(" 行 × ") + f.cols + L.T(" 列まで)"));
        }
        internal CellFmt First() { return F.GetFmt(R1, C1) ?? new CellFmt(); }
        internal void Mod(FmtFn fn)
        {
            for (int r = R1; r <= R2; r++) for (int c = C1; c <= C2; c++)
                {
                    CellFmt o = F.GetFmt(r, c), n = o == null ? new CellFmt() : o.Clone();
                    fn(n);
                    F.PutFmt(r, c, n);
                }
        }
        public object Value
        {
            get { object v = F.sheet.Eval(R1, C1); return v is Err ? v.ToString() : v; }
            set { string s = MacroHost.ToRaw(value); for (int r = R1; r <= R2; r++) for (int c = C1; c <= C2; c++) F.MacroSet(r, c, s); }
        }
        public string Formula
        {
            get { return F.sheet.Raw(R1, C1) ?? ""; }
            set { for (int r = R1; r <= R2; r++) for (int c = C1; c <= C2; c++) F.MacroSet(r, c, Sheet.IsFormula(value) ? Refs.Shift(value, r - R1, c - C1) : value); }
        }
        public string Text { get { return F.sheet.Display(R1, C1); } }
        public int Row { get { return R1 + 1; } }
        public int Column { get { return C1 + 1; } }
        public int Count { get { return (R2 - R1 + 1) * (C2 - C1 + 1); } }
        public string Address { get { return Sheet.ColName(C1) + (R1 + 1) + (Count == 1 ? "" : ":" + Sheet.ColName(C2) + (R2 + 1)); } }
        public MacroRange Offset(int rows, int cols) { return new MacroRange(F, R1 + rows, C1 + cols, R2 + rows, C2 + cols); }
        public MacroRange Resize(int rows, int cols) { return new MacroRange(F, R1, C1, R1 + rows - 1, C1 + cols - 1); }
        public MacroRange Cells(int row, int col) { return new MacroRange(F, R1 + row - 1, C1 + col - 1, R1 + row - 1, C1 + col - 1); }
        public MacroRange End(int direction)
        {
            int r = R1, c = C1;
            F.Edge(ref r, ref c, direction == MacroHost.xlUp ? -1 : direction == MacroHost.xlDown ? 1 : 0, direction == MacroHost.xlToLeft ? -1 : direction == MacroHost.xlToRight ? 1 : 0);
            return new MacroRange(F, r, c, r, c);
        }
        public MacroFont Font { get { MacroFont f = new MacroFont(); f.R = this; return f; } }
        public MacroInterior Interior { get { MacroInterior f = new MacroInterior(); f.R = this; return f; } }
        public void ClearContents() { for (int r = R1; r <= R2; r++) for (int c = C1; c <= C2; c++) F.MacroSet(r, c, null); }
        public void ClearFormats() { SetBorder("none"); for (int r = R1; r <= R2; r++) for (int c = C1; c <= C2; c++) F.PutFmt(r, c, null); }
        // 罫線: "all"(格子) "outline"(外枠) "thick"(太い外枠) "top" "bottom" "left" "right" "none"(枠なし)
        public void SetBorder(string kind)
        {
            string k = (kind ?? "").Trim().ToLowerInvariant();
            if (Array.IndexOf(new string[] { "none", "all", "outline", "thick", "top", "bottom", "left", "right" }, k) < 0)
                throw new ArgumentException(L.T("SetBorder に指定できるのは all / outline / thick / top / bottom / left / right / none です"));
            foreach (FChange x in F.BorderChanges(R1, C1, R2, C2, k)) F.PutFmt(x.R, x.C, x.New);
        }
        public void Clear() { ClearContents(); ClearFormats(); }
        public void Select()
        {
            F.grid.CurrentCell = F.Cell(C1, R1);
            if (Count > 1) F.SelectRect(R1, C1, R2, C2);
        }
        public System.Collections.IEnumerator GetEnumerator()
        {
            for (int r = R1; r <= R2; r++) for (int c = C1; c <= C2; c++) yield return new MacroRange(F, r, c, r, c);
        }
        public override string ToString() { return Text; }
    }
    public class MacroHost
    {
        internal MainForm F;
        public const int xlUp = 1, xlDown = 2, xlToLeft = 3, xlToRight = 4;
        public const int vbBlack = 0, vbRed = 255, vbGreen = 65280, vbYellow = 65535, vbBlue = 16711680, vbMagenta = 16711935, vbCyan = 16776960, vbWhite = 16777215;
        internal static int ToArgb(int bgr) { return unchecked((int)0xFF000000) | ((bgr & 255) << 16) | (bgr & 0xFF00) | ((bgr >> 16) & 255); }
        internal static int FromArgb(int argb) { return ((argb & 255) << 16) | (argb & 0xFF00) | ((argb >> 16) & 255); }
        internal static string ToRaw(object v)
        {
            if (v == null) return null;
            if (v is string) return (string)v;
            if (v is bool) return (bool)v ? "TRUE" : "FALSE";
            if (v is DateTime) { DateTime d = (DateTime)v; return d.ToString(d.TimeOfDay.Ticks == 0 ? "yyyy/MM/dd" : "yyyy/MM/dd HH:mm:ss"); }
            if (v is MacroRange) return ToRaw(((MacroRange)v).Value);
            IFormattable f = v as IFormattable;
            return f != null ? f.ToString(null, CultureInfo.InvariantCulture) : v.ToString();
        }
        public MacroRange Range(string address)
        {
            string[] p = (address ?? "").Replace("$", "").Split(':');
            int r1, c1, r2, c2; bool a, b;
            if (p.Length > 2 || !Refs.TryParse(p[0].Trim(), out r1, out c1, out a, out b)) throw new ArgumentException(L.T("セル番地が正しくありません: ") + address);
            r2 = r1; c2 = c1;
            if (p.Length == 2 && !Refs.TryParse(p[1].Trim(), out r2, out c2, out a, out b)) throw new ArgumentException(L.T("セル番地が正しくありません: ") + address);
            return new MacroRange(F, r1, c1, r2, c2);
        }
        public MacroRange Cells(int row, int column) { return new MacroRange(F, row - 1, column - 1, row - 1, column - 1); }
        public MacroRange ActiveCell { get { DataGridViewCell c = F.grid.CurrentCell; return new MacroRange(F, c.RowIndex, c.ColumnIndex, c.RowIndex, c.ColumnIndex); } }
        public MacroRange Selection { get { int r1, c1, r2, c2; F.SelBounds(out r1, out c1, out r2, out c2); return new MacroRange(F, r1, c1, r2, c2); } }
        public MacroAxis Rows { get { MacroAxis x = new MacroAxis(); x.N = F.rows; return x; } }
        public MacroAxis Columns { get { MacroAxis x = new MacroAxis(); x.N = F.cols; return x; } }
        public int LastRow() { int r, c; F.sheet.Used(out r, out c); return r + 1; }
        public int LastRow(int column)
        {
            int r, c; F.sheet.Used(out r, out c);
            for (; r >= 0; r--) if (F.sheet.Raw(r, column - 1) != null) return r + 1;
            return 0;
        }
        public int LastColumn() { int r, c; F.sheet.Used(out r, out c); return c + 1; }
        public void InsertRows(int row, int count) { F.StructureCore(true, row - 1, Math.Max(1, count)); }
        public void InsertRows(int row) { InsertRows(row, 1); }
        public void DeleteRows(int row, int count) { F.StructureCore(true, row - 1, -Math.Max(1, count)); }
        public void DeleteRows(int row) { DeleteRows(row, 1); }
        public void InsertColumns(int column, int count) { F.StructureCore(false, column - 1, Math.Max(1, count)); }
        public void InsertColumns(int column) { InsertColumns(column, 1); }
        public void DeleteColumns(int column, int count) { F.StructureCore(false, column - 1, -Math.Max(1, count)); }
        public void DeleteColumns(int column) { DeleteColumns(column, 1); }
        public void Status(object message) { F.Msg(Convert.ToString(message)); }
    }

    // ---------------------------------------------------------------- オートフィルの連続データ
    // 元のセルの並び (src) から、k 番目 (0 = 元の先頭。元より上・左は負) の値を作る
    class FillSeries
    {
        string[] src; int n; bool ctrl;
        int mode;            // 0=セルごとにコピー (数式はずらす、末尾の数字は周回ごとに +1) 1=数値の等差 2=日付 3=文字+数字 4=曜日や月などの並び
        double a, b; bool pct;
        DateTime d0; double stepDays; int stepMonths; char dsep; bool dpad;
        string pre, suf; int width;
        string[] list; int idx0, lstep; int caseMode;
        static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        static readonly Regex NumRx = new Regex(@"^(.*?)(\d{1,15})(\D*)$", RegexOptions.Singleline);
        static readonly Regex DateRx = new Regex(@"^(\d{4})([/\-])(\d{1,2})\2(\d{1,2})$");
        static readonly string[][] Lists = {
            new string[] { "日", "月", "火", "水", "木", "金", "土" },
            new string[] { "日曜日", "月曜日", "火曜日", "水曜日", "木曜日", "金曜日", "土曜日" },
            new string[] { "Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat" },
            new string[] { "Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday" },
            new string[] { "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec" },
            new string[] { "January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December" },
            new string[] { "1月", "2月", "3月", "4月", "5月", "6月", "7月", "8月", "9月", "10月", "11月", "12月" },
            new string[] { "第1四半期", "第2四半期", "第3四半期", "第4四半期" },
            new string[] { "Q1", "Q2", "Q3", "Q4" },
            new string[] { "子", "丑", "寅", "卯", "辰", "巳", "午", "未", "申", "酉", "戌", "亥" },
        };

        // 先頭の 0 や 16 桁以上の数字は、数値ではなく文字として扱う (CSV のコードや番号を壊さないため)
        internal static bool IsPlainNumber(string s, out double v, out bool percent)
        {
            v = 0; percent = false;
            if (s == null) return false;
            string t = s.Trim();
            if (t.Length == 0 || t[0] == '+') return false;
            string body = t.TrimStart('-');
            if (body.Length > 1 && body[0] == '0' && body[1] != '.') return false;
            int digits = 0; foreach (char ch in body) if (char.IsDigit(ch)) digits++;
            if (digits > 15) return false;
            if (!Sheet.TryNum(t, out v)) return false;
            percent = t.EndsWith("%", StringComparison.Ordinal);
            if (percent) v *= 100;
            return true;
        }
        static bool TryDate(string s, out DateTime d, out char sep, out bool pad)
        {
            d = DateTime.MinValue; sep = '/'; pad = false;
            if (s == null) return false;
            Match m = DateRx.Match(s.Trim());
            if (!m.Success) return false;
            sep = m.Groups[2].Value[0];
            pad = m.Groups[3].Value.Length == 2;   // 月が 2 桁 (01) なら 0 埋めでそろえる
            try { d = new DateTime(int.Parse(m.Groups[1].Value), int.Parse(m.Groups[3].Value), int.Parse(m.Groups[4].Value)); return true; }
            catch (ArgumentException) { return false; }
        }
        static void Fit(double[] ys, out double a, out double b)
        {
            int n = ys.Length;
            if (n == 1) { a = ys[0]; b = 1; return; }
            double mx = (n - 1) / 2.0, my = 0;
            foreach (double y in ys) my += y;
            my /= n;
            double num = 0, den = 0;
            for (int i = 0; i < n; i++) { num += (i - mx) * (ys[i] - my); den += (i - mx) * (i - mx); }
            b = num / den; a = my - b * mx;
        }
        public FillSeries(string[] s, bool ctrlKey)
        {
            src = s; n = s.Length; ctrl = ctrlKey; mode = 0;
            foreach (string x in s) if (x == null || Sheet.IsFormula(x)) return;

            // 数値: 1 つなら Excel と同じくコピー (Ctrl で連番)、2 つ以上なら等差で伸ばす (Ctrl でコピー)
            double[] ys = new double[n]; bool allNum = true, anyPct = false, allPct = true;
            for (int i = 0; i < n; i++)
            {
                bool pc;
                if (!IsPlainNumber(s[i], out ys[i], out pc)) { allNum = false; break; }
                anyPct |= pc; allPct &= pc;
            }
            if (allNum && anyPct == allPct)
            {
                if ((n == 1) == ctrl) { Fit(ys, out a, out b); pct = allPct; mode = 1; }
                return;
            }
            if (ctrl) return;

            // 日付: 1 日ずつ。2 つ以上なら間隔をそろえる (日付が同じで月が違えば月ごと)
            DateTime[] ds = new DateTime[n]; bool allDate = true;
            for (int i = 0; i < n; i++) { char sp; bool pd; if (!TryDate(s[i], out ds[i], out sp, out pd)) { allDate = false; break; } if (i == 0) { dsep = sp; dpad = pd; } }
            if (allDate)
            {
                d0 = ds[0]; stepDays = 1;
                if (n >= 2)
                {
                    int months = (ds[1].Year * 12 + ds[1].Month) - (ds[0].Year * 12 + ds[0].Month);
                    if (ds[1].Day == ds[0].Day && months != 0) { stepMonths = months; stepDays = 0; }
                    else stepDays = (ds[n - 1] - ds[0]).TotalDays / (n - 1);
                }
                mode = 2; return;
            }

            // 曜日・月・四半期などの並び
            foreach (string[] L in Lists)
            {
                int[] idx = new int[n]; bool all = true;
                for (int i = 0; i < n && all; i++)
                {
                    idx[i] = Array.FindIndex(L, delegate(string x) { return string.Equals(x, s[i].Trim(), StringComparison.OrdinalIgnoreCase); });
                    all = idx[i] >= 0;
                }
                if (!all) continue;
                list = L; idx0 = idx[0];
                lstep = n == 1 ? 1 : ((idx[1] - idx[0]) % L.Length + L.Length) % L.Length;
                if (lstep == 0) return;
                string t0 = s[0].Trim();
                caseMode = t0 == t0.ToUpperInvariant() && t0 != t0.ToLowerInvariant() ? 1 : t0 == t0.ToLowerInvariant() && t0 != t0.ToUpperInvariant() ? 2 : 0;
                mode = 4; return;
            }

            // 末尾に数字のある文字 (item1, No.001, 第1回 など)。前後の文字がそろっていれば等差で伸ばす
            Match m0 = NumRx.Match(s[0]);
            if (!m0.Success) return;
            pre = m0.Groups[1].Value; suf = m0.Groups[3].Value;
            double[] ns = new double[n];
            for (int i = 0; i < n; i++)
            {
                Match m = NumRx.Match(s[i]);
                if (!m.Success || m.Groups[1].Value != pre || m.Groups[3].Value != suf) return;
                ns[i] = double.Parse(m.Groups[2].Value, Inv);
            }
            string dg = m0.Groups[2].Value;
            width = dg.Length > 1 && dg[0] == '0' ? dg.Length : 0;
            Fit(ns, out a, out b);
            mode = 3;
        }
        public string Value(int k, bool vertical)
        {
            int m = ((k % n) + n) % n, cyc = (k - m) / n;
            switch (mode)
            {
                case 1:
                    {
                        double x = Math.Round(a + b * k, 10);
                        return pct ? Sheet.FormatNum(x) + "%" : Sheet.FormatNum(x);
                    }
                case 2:
                    try
                    {
                        DateTime d = stepMonths != 0 ? d0.AddMonths(stepMonths * k) : d0.AddDays(Math.Round(stepDays * k));
                        string f = dpad ? "yyyy'" + dsep + "'MM'" + dsep + "'dd" : "yyyy'" + dsep + "'M'" + dsep + "'d";
                        return d.ToString(f, Inv);
                    }
                    catch (ArgumentOutOfRangeException) { return src[m]; }
                case 3:
                    {
                        long v = Math.Abs((long)Math.Round(a + b * k));
                        return pre + v.ToString(Inv).PadLeft(width, '0') + suf;
                    }
                case 4:
                    {
                        string v = list[(((idx0 + lstep * k) % list.Length) + list.Length) % list.Length];
                        return caseMode == 1 ? v.ToUpperInvariant() : caseMode == 2 ? v.ToLowerInvariant() : v;
                    }
            }
            string s0 = src[m];
            if (s0 == null) return null;
            if (Sheet.IsFormula(s0)) return Refs.Shift(s0, vertical ? k - m : 0, vertical ? 0 : k - m);
            double dv; bool pc;
            if (ctrl || cyc == 0 || IsPlainNumber(s0, out dv, out pc)) return s0;
            DateTime dd; char sp; bool pd;
            if (TryDate(s0, out dd, out sp, out pd)) return s0;
            Match mm = NumRx.Match(s0);
            if (!mm.Success) return s0;
            string g = mm.Groups[2].Value;
            long nv = Math.Abs(long.Parse(g, Inv) + cyc);
            return mm.Groups[1].Value + nv.ToString(Inv).PadLeft(g.Length > 1 && g[0] == '0' ? g.Length : 0, '0') + mm.Groups[3].Value;
        }
    }

    // ---------------------------------------------------------------- ダークモードの配色
    class DarkColors : ProfessionalColorTable
    {
        static readonly Color B = Color.FromArgb(24, 24, 24), M = Color.FromArgb(32, 32, 32), H = Color.FromArgb(62, 62, 66), Ln = Color.FromArgb(70, 70, 70), P = Color.FromArgb(0, 90, 158);
        public override Color ToolStripGradientBegin { get { return B; } }
        public override Color ToolStripGradientMiddle { get { return B; } }
        public override Color ToolStripGradientEnd { get { return B; } }
        public override Color ToolStripBorder { get { return B; } }
        public override Color ToolStripPanelGradientBegin { get { return B; } }
        public override Color ToolStripPanelGradientEnd { get { return B; } }
        public override Color ToolStripContentPanelGradientBegin { get { return B; } }
        public override Color ToolStripContentPanelGradientEnd { get { return B; } }
        public override Color MenuStripGradientBegin { get { return B; } }
        public override Color MenuStripGradientEnd { get { return B; } }
        public override Color StatusStripGradientBegin { get { return B; } }
        public override Color StatusStripGradientEnd { get { return B; } }
        public override Color ToolStripDropDownBackground { get { return M; } }
        public override Color ImageMarginGradientBegin { get { return M; } }
        public override Color ImageMarginGradientMiddle { get { return M; } }
        public override Color ImageMarginGradientEnd { get { return M; } }
        public override Color MenuBorder { get { return Ln; } }
        public override Color MenuItemBorder { get { return Ln; } }
        public override Color MenuItemSelected { get { return H; } }
        public override Color MenuItemSelectedGradientBegin { get { return H; } }
        public override Color MenuItemSelectedGradientEnd { get { return H; } }
        public override Color MenuItemPressedGradientBegin { get { return M; } }
        public override Color MenuItemPressedGradientMiddle { get { return M; } }
        public override Color MenuItemPressedGradientEnd { get { return M; } }
        public override Color ButtonSelectedHighlight { get { return H; } }
        public override Color ButtonSelectedGradientBegin { get { return H; } }
        public override Color ButtonSelectedGradientMiddle { get { return H; } }
        public override Color ButtonSelectedGradientEnd { get { return H; } }
        public override Color ButtonSelectedBorder { get { return Ln; } }
        public override Color ButtonPressedGradientBegin { get { return P; } }
        public override Color ButtonPressedGradientMiddle { get { return P; } }
        public override Color ButtonPressedGradientEnd { get { return P; } }
        public override Color ButtonPressedBorder { get { return Ln; } }
        public override Color ButtonCheckedGradientBegin { get { return P; } }
        public override Color ButtonCheckedGradientMiddle { get { return P; } }
        public override Color ButtonCheckedGradientEnd { get { return P; } }
        public override Color ButtonCheckedHighlight { get { return P; } }
        public override Color CheckBackground { get { return P; } }
        public override Color CheckSelectedBackground { get { return P; } }
        public override Color CheckPressedBackground { get { return P; } }
        public override Color SeparatorDark { get { return Ln; } }
        public override Color SeparatorLight { get { return B; } }
        public override Color GripDark { get { return Ln; } }
        public override Color GripLight { get { return B; } }
        public override Color OverflowButtonGradientBegin { get { return B; } }
        public override Color OverflowButtonGradientMiddle { get { return B; } }
        public override Color OverflowButtonGradientEnd { get { return B; } }
    }
    class ThemeRenderer : ToolStripProfessionalRenderer
    {
        Color fore;
        public ThemeRenderer(ProfessionalColorTable t, Color foreColor) : base(t) { fore = foreColor; RoundedEdges = false; }
        protected override void OnRenderItemText(ToolStripItemTextRenderEventArgs e)
        {
            e.TextColor = e.Item.Enabled ? fore : Color.FromArgb(110, 110, 110);
            base.OnRenderItemText(e);
        }
        protected override void OnRenderArrow(ToolStripArrowRenderEventArgs e)
        {
            e.ArrowColor = fore;
            base.OnRenderArrow(e);
        }
    }

    // ---------------------------------------------------------------- マクロの編集画面
    class MacroForm : Form
    {
        MainForm o; TextBox code, outBox;
        public MacroForm(MainForm owner, float scale)
        {
            o = owner;
            Text = L.T("マクロの編集"); Font = owner.Font; Icon = MainForm.AppIcon(); ShowInTaskbar = false; KeyPreview = true;
            StartPosition = FormStartPosition.Manual;
            ClientSize = new Size((int)(760 * scale), (int)(540 * scale));
            Location = new Point(owner.Left + (int)(60 * scale), owner.Top + (int)(60 * scale));
            code = new TextBox();
            code.Multiline = true; code.AcceptsTab = true; code.AcceptsReturn = true; code.WordWrap = false; code.ScrollBars = ScrollBars.Both;
            code.Dock = DockStyle.Fill; code.MaxLength = 0; code.HideSelection = false; code.Font = new Font("MS Gothic", 11f);
            if (owner.dark) { code.BackColor = Color.FromArgb(12, 12, 12); code.ForeColor = Color.FromArgb(204, 204, 204); }
            outBox = new TextBox();
            outBox.Multiline = true; outBox.ReadOnly = true; outBox.Dock = DockStyle.Bottom; outBox.Height = (int)(96 * scale); outBox.ScrollBars = ScrollBars.Vertical;
            outBox.Text = L.T("F5: カーソルのある Sub を実行 / Ctrl+S: 保存");
            ToolStrip ts = new ToolStrip(); ts.GripStyle = ToolStripGripStyle.Hidden;
            ToolStripButton run = new ToolStripButton(L.T("▶ 実行 (F5)")); run.Click += delegate { RunCurrent(); };
            ToolStripButton save = new ToolStripButton(L.T("保存 (Ctrl+S)")); save.Click += delegate { o.SaveMacros(code.Text); outBox.Text = L.T("保存しました"); };
            ts.Items.Add(run); ts.Items.Add(new ToolStripSeparator()); ts.Items.Add(save);
            Controls.Add(code); Controls.Add(outBox); Controls.Add(ts);
            KeyDown += delegate(object s, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.F5) { e.SuppressKeyPress = true; RunCurrent(); }
                else if (e.Control && e.KeyCode == Keys.S) { e.SuppressKeyPress = true; o.SaveMacros(code.Text); outBox.Text = L.T("保存しました"); }
                else if (e.Control && e.KeyCode == Keys.A) { e.SuppressKeyPress = true; code.SelectAll(); }
            };
            FormClosing += delegate(object s, FormClosingEventArgs e)
            {
                o.SaveMacros(code.Text);
                if (e.CloseReason == CloseReason.UserClosing) { e.Cancel = true; Hide(); }
            };
        }
        public string CodeText { get { return code.Text; } }
        public void SetText(string t) { code.Text = t.Replace("\r\n", "\n").Replace("\n", "\r\n"); code.SelectionStart = code.TextLength; code.ScrollToCaret(); }
        void RunCurrent()
        {
            o.SaveMacros(code.Text);
            string name = MainForm.SubAt(code.Text, code.SelectionStart);
            if (name == null) { outBox.Text = L.T("実行できる Sub がありません。  例:  Sub Test()  ...  End Sub"); return; }
            string err;
            outBox.Text = o.RunMacro(code.Text, name, out err) ? L.T("「") + name + L.T("」を実行しました (") + DateTime.Now.ToString("H:mm:ss") + ")" : err;
        }
    }

    // ---------------------------------------------------------------- 検索ダイアログ
    class FindForm : Form
    {
        TextBox q, r; CheckBox cs; MainForm o;
        public FindForm(MainForm owner, float scale)
        {
            o = owner;
            Text = L.T("検索と置換"); Font = owner.Font;
            FormBorderStyle = FormBorderStyle.FixedToolWindow; StartPosition = FormStartPosition.Manual; ShowInTaskbar = false;
            AutoSize = true; AutoSizeMode = AutoSizeMode.GrowAndShrink; KeyPreview = true;
            TableLayoutPanel t = new TableLayoutPanel();
            t.ColumnCount = 2; t.AutoSize = true; t.AutoSizeMode = AutoSizeMode.GrowAndShrink; t.Padding = new Padding(8); t.Dock = DockStyle.Fill;
            q = new TextBox(); q.Width = (int)(280 * scale);
            r = new TextBox(); r.Width = (int)(280 * scale);
            cs = new CheckBox(); cs.Text = L.T("大文字と小文字を区別する"); cs.AutoSize = true;
            t.Controls.Add(Lbl(L.T("検索する文字列")), 0, 0); t.Controls.Add(q, 1, 0);
            t.Controls.Add(Lbl(L.T("置換後の文字列")), 0, 1); t.Controls.Add(r, 1, 1);
            t.Controls.Add(cs, 1, 2);
            FlowLayoutPanel fl = new FlowLayoutPanel();
            fl.AutoSize = true; fl.FlowDirection = FlowDirection.RightToLeft; fl.Dock = DockStyle.Fill;
            Button bClose = Btn(L.T("閉じる"), delegate { Hide(); });
            Button bAll = Btn(L.T("すべて置換"), delegate { o.ReplaceAll(q.Text, r.Text, cs.Checked); });
            Button bRep = Btn(L.T("置換"), delegate { o.ReplaceOne(q.Text, r.Text, cs.Checked); });
            Button bNext = Btn(L.T("次を検索"), delegate { o.FindNext(q.Text, cs.Checked); });
            fl.Controls.Add(bClose); fl.Controls.Add(bAll); fl.Controls.Add(bRep); fl.Controls.Add(bNext);
            t.Controls.Add(fl, 0, 3); t.SetColumnSpan(fl, 2);
            Controls.Add(t);
            AcceptButton = bNext;
            KeyDown += delegate(object s, KeyEventArgs e) { if (e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; Hide(); } };
            FormClosing += delegate(object s, FormClosingEventArgs e) { if (e.CloseReason == CloseReason.UserClosing) { e.Cancel = true; Hide(); } };
        }
        Label Lbl(string s) { Label l = new Label(); l.Text = s; l.AutoSize = true; l.Anchor = AnchorStyles.Left; l.Margin = new Padding(3, 6, 8, 6); return l; }
        Button Btn(string s, EventHandler h) { Button b = new Button(); b.Text = s; b.AutoSize = true; b.Click += h; b.Margin = new Padding(4, 8, 0, 0); return b; }
        public void FocusQuery() { q.Focus(); q.SelectAll(); }
    }

    // ---------------------------------------------------------------- 起動
    static class Program
    {
        [DllImport("user32.dll")] static extern bool SetProcessDPIAware();

        [STAThread]
        static void Main(string[] args)
        {
            // 動作確認用の起動オプション (--selftest / --shot / --dbtest など) は、
            // YUURI_TEST を定義して作った試験用の exe にだけ入れる。build.bat で作る通常の exe には入らない
#if YUURI_TEST
            bool test = args.Length >= 2 && args[0] == "--selftest";
            MainForm.Automated = args.Length >= 2 && args[0].StartsWith("--", StringComparison.Ordinal);
#else
            bool test = false;
#endif
            if (!test) try { SetProcessDPIAware(); } catch (Exception) { }
            string file = args.Length > 0 ? args[0] : null;
            Thread t = new Thread(delegate()
            {
                if (test) { File.WriteAllText(args[1], SelfTest(), new UTF8Encoding(false)); return; }
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
#if YUURI_TEST
                if (args.Length >= 3 && args[0] == "--xlsxdump")
                {
                    MainForm xf = new MainForm(null);
                    Dictionary<long, string> xc; Dictionary<long, CellFmt> xfm; Dictionary<int, double> xw; int xr, xcc;
                    StringBuilder o = new StringBuilder();
                    try
                    {
                        xf.LoadXlsx(args[1], out xc, out xfm, out xw, out xr, out xcc);
                        List<long> ks = new List<long>(xc.Keys); foreach (long k in xfm.Keys) if (!xc.ContainsKey(k)) ks.Add(k); ks.Sort();
                        foreach (long k in ks)
                        {
                            string v; xc.TryGetValue(k, out v); CellFmt f; xfm.TryGetValue(k, out f);
                            o.Append(Sheet.ColName(Sheet.KeyC(k)) + (Sheet.KeyR(k) + 1) + "\t" + (v ?? "") + "\t");
                            if (f != null) o.Append((f.B ? "B" : "") + (f.I ? "I" : "") + (f.U ? "U" : "") + (f.Fg != 0 ? " fg=" + (f.Fg & 0xFFFFFF).ToString("X6") : "") + (f.Bg != 0 ? " bg=" + (f.Bg & 0xFFFFFF).ToString("X6") : "") +
                                (f.Bd != 0 ? " bd=" + f.Bd : "") + (f.Fn != null ? " font=" + f.Fn : "") + (f.Sz > 0 ? " sz=" + f.Sz : ""));
                            o.AppendLine();
                        }
                        foreach (KeyValuePair<int, double> kv in xw) o.AppendLine("col " + Sheet.ColName(kv.Key) + " width=" + kv.Value);
                    }
                    catch (Exception ex) { o.AppendLine("EXCEPTION " + ex); }
                    File.WriteAllText(args[2], o.ToString(), new UTF8Encoding(false));
                    return;
                }
                if (args.Length >= 3 && args[0] == "--dbscan") { MainForm ds = new MainForm(args[2]); ds.DbScanMode(args[1]); Application.Run(ds); return; }
                if (args.Length >= 3 && args[0] == "--dbtest") { MainForm df = new MainForm(args[2]); df.DbTestMode(args[1]); Application.Run(df); return; }
                if (args.Length >= 2 && args[0] == "--bench") { MainForm bf = new MainForm(args.Length > 2 ? args[2] : null); bf.BenchMode(args[1]); Application.Run(bf); return; }
                if (args.Length >= 3 && args[0] == "--screenshot") { MainForm ss = new MainForm(args[2]); ss.ScreenshotMode(args[1], args.Length > 3 ? args[3] : null); Application.Run(ss); return; }
                if (args.Length >= 3 && args[0] == "--shot") { MainForm sf = new MainForm(args[2]); sf.ShotMode(args[1]); Application.Run(sf); return; }
#endif
                Application.Run(new MainForm(file));
            }, 16 * 1024 * 1024);   // 長い数式の連鎖でもスタックが足りるように
            t.SetApartmentState(ApartmentState.STA);
            t.Start(); t.Join();
        }

        static string SelfTest()
        {
            StringBuilder sb = new StringBuilder();
            Sheet s = new Sheet();
            string[][] init = {
                new string[]{"品名","単価","数量","小計"},
                new string[]{"りんご","120","3","=B2*C2"},
                new string[]{"みかん","80","10","=B3*C3"},
                new string[]{"ぶどう","450","2","=B4*C4"},
                new string[]{"合計","","=SUM(C2:C4)","=SUM(D2:D4)"},
            };
            for (int r = 0; r < init.Length; r++) for (int c = 0; c < init[r].Length; c++) s.SetRaw(r, c, init[r][c]);
            string[] fs = {
                "=D5", "=1+2*3", "=(1+2)*3", "=2^10", "=-3^2", "=10/4", "=1/0", "=0.1+0.2", "=50%", "=\"a\"&\"b\"&1",
                "=AVERAGE(B2:B4)", "=MAX(D2:D4)", "=MIN(D2:D4)", "=COUNT(A1:D5)", "=COUNTA(A1:D5)",
                "=IF(D5>2000,\"多い\",\"少ない\")", "=ROUND(1.005,2)", "=ROUND(1234.5,-2)", "=ROUNDUP(1.21,1)", "=ROUNDDOWN(-1.29,1)",
                "=INT(-1.5)", "=MOD(-7,3)", "=LEN(A2)", "=LEFT(A2,2)", "=MID(\"abcdef\",2,3)", "=UPPER(\"abc\")",
                "=VLOOKUP(\"みかん\",A2:D4,4,FALSE)", "=VLOOKUP(\"なし\",A2:D4,2,FALSE)", "=COUNTIF(B2:B4,\">=100\")", "=SUMIF(A2:A4,\"りんご\",D2:D4)",
                "=IFERROR(1/0,\"err\")", "=FOO(1)", "=1+", "=A1+1", "=SUM(B2:B4,1000)", "=B2=120", "=\"abc\"<>\"ABC\"",
                "=SUBSTITUTE(\"a-b-c\",\"-\",\"+\")", "=FIND(\"c\",\"abc\")", "=AND(1,TRUE)", "=SQRT(-1)", "=1e3+1", "=$B$2+B$3",
            };
            foreach (string f in fs) { s.SetRaw(10, 10, f); sb.AppendLine(f + "\t→ " + Sheet.Fmt(s.Eval(10, 10))); }
            s.SetRaw(10, 10, null);
            s.SetRaw(20, 0, "=A22"); s.SetRaw(21, 0, "=A21");
            sb.AppendLine("循環参照\t→ " + Sheet.Fmt(s.Eval(20, 0)));
            s.SetRaw(20, 0, null); s.SetRaw(21, 0, null);
            for (int r = 0; r < 3000; r++) s.SetRaw(r, 30, r == 0 ? "1" : "=AE" + r + "+1");
            sb.AppendLine("3000段の連鎖\t→ " + Sheet.Fmt(s.Eval(2999, 30)));
            sb.AppendLine("Shift(=SUM(A1:$B$2)+C3, 2,1)\t→ " + Refs.Shift("=SUM(A1:$B$2)+C3+LOG10(5)&\"A1\"", 2, 1));
            sb.AppendLine("行3を削除 =SUM(D2:D4)+D3+D5\t→ " + Refs.Restructure("=SUM(D2:D4)+D3+D5", true, 2, -1));
            sb.AppendLine("行4を削除 =SUM(D2:D4)\t→ " + Refs.Restructure("=SUM(D2:D4)", true, 3, -1));
            sb.AppendLine("行2に2行挿入 =SUM(D2:D4)+A1\t→ " + Refs.Restructure("=SUM(D2:D4)+A1", true, 1, 2));
            sb.AppendLine("列Bを削除 =B2*C2\t→ " + Refs.Restructure("=B2*C2", false, 1, -1));
            List<string[]> p = Csv.Parse("a,\"b,1\",\"c\"\"q\"\r\n1,,3\n\"x\ny\",z", ',');
            foreach (string[] row in p) sb.AppendLine("CSV[" + row.Length + "]\t→ " + string.Join(" | ", row).Replace("\n", "\\n"));
            sb.AppendLine("Quote\t→ " + Csv.Quote("a,\"b\"", ','));
            int sk; sb.AppendLine("SJIS判定\t→ " + Csv.Detect(Encoding.GetEncoding(932).GetBytes("品名,単価"), out sk).CodePage);
            sb.AppendLine("UTF8判定\t→ " + Csv.Detect(new UTF8Encoding(false).GetBytes("品名,単価"), out sk).CodePage);
            return sb.ToString();
        }
    }
}
