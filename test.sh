#!/bin/sh
# Compiles the workbook engine and its tests for the host JVM, then runs them against test-data/sample.xlsx.
# Needs no Android SDK. Output goes to a temporary folder that is removed afterwards.
set -e
HERE="$(cd "$(dirname "$0")" && pwd)"
JDK="${JDK:-${JAVA_HOME:-/home/node/tools/jdk}}"
OUT="$(mktemp -d)"
trap 'rm -rf "$OUT"' EXIT
"$JDK/bin/javac" --release 8 -encoding UTF-8 -d "$OUT" \
    "$HERE"/src/com/hyv/excelviewer/xlsx/*.java \
    "$HERE/src/com/hyv/excelviewer/OpenChoice.java" \
    "$HERE/src/com/hyv/excelviewer/EditHistory.java" \
    "$HERE/src/com/hyv/excelviewer/SelectionEdit.java" \
    "$HERE/src/com/hyv/excelviewer/GridZoom.java" \
    "$HERE/src/com/hyv/excelviewer/ViewMode.java" \
    "$HERE/src/com/hyv/excelviewer/RecentList.java" \
    "$HERE/src/com/hyv/excelviewer/RecentMenu.java" \
    "$HERE/src/com/hyv/excelviewer/RecentAccess.java" \
    "$HERE/src/com/hyv/excelviewer/RecentRelink.java" \
    "$HERE/src/com/hyv/excelviewer/RecentCopies.java" \
    "$HERE/src/com/hyv/excelviewer/MenuRows.java" \
    "$HERE/src/com/hyv/excelviewer/PrintHtml.java" \
    "$HERE/src/com/hyv/excelviewer/PdfPages.java" \
    "$HERE/src/com/hyv/excelviewer/BarButtons.java" \
    "$HERE/src/com/hyv/excelviewer/SheetTabs.java" \
    "$HERE/src/com/hyv/excelviewer/ShareFile.java" \
    "$HERE/src/com/hyv/excelviewer/RedrawRule.java" \
    "$HERE/src/com/hyv/excelviewer/GridSize.java" \
    "$HERE/src/com/hyv/excelviewer/ViewInfo.java" \
    "$HERE/src/com/hyv/excelviewer/ToolsPanel.java" \
    "$HERE/src/com/hyv/excelviewer/DarkMode.java" \
    "$HERE/src/com/hyv/excelviewer/PhoneFit.java" \
    "$HERE/src/com/hyv/excelviewer/FileKind.java" \
    "$HERE/src/com/hyv/excelviewer/TypeIcon.java" \
    "$HERE/src/com/hyv/excelviewer/Resize.java" \
    "$HERE/src/com/hyv/excelviewer/docx/DocxImages.java" \
    "$HERE/src/com/hyv/excelviewer/docx/DocxReader.java" \
    "$HERE/src/com/hyv/excelviewer/docx/DocxEdit.java" \
    "$HERE/src/com/hyv/excelviewer/docx/ListNumbers.java" \
    "$HERE/src/com/hyv/excelviewer/docx/WordStyles.java" \
    "$HERE/src/com/hyv/excelviewer/docx/WordFormat.java" \
    "$HERE/src/com/hyv/excelviewer/WordLayout.java" \
    "$HERE/src/com/hyv/excelviewer/WordPaper.java" \
    "$HERE/src/com/hyv/excelviewer/WordCursor.java" \
    "$HERE/src/com/hyv/excelviewer/WordDirection.java" \
    "$HERE/src/com/hyv/excelviewer/WordText.java" \
    "$HERE/src/com/hyv/excelviewer/WordCaret.java" \
    "$HERE/src/com/hyv/excelviewer/WordBar.java" \
    "$HERE/src/com/hyv/excelviewer/WordFit.java" \
    "$HERE/src/com/hyv/excelviewer/WordMenu.java" \
    "$HERE/test/com/hyv/excelviewer/WordDirectionTest.java" \
    "$HERE/test/com/hyv/excelviewer/WordCaretTest.java" \
    "$HERE/test/com/hyv/excelviewer/WordBarTest.java" \
    "$HERE/test/com/hyv/excelviewer/WordFitTest.java" \
    "$HERE/test/com/hyv/excelviewer/WordMenuTest.java" \
    "$HERE/test/com/hyv/excelviewer/WordTextSelectTest.java" \
    "$HERE/test/com/hyv/excelviewer/MenuTest.java" \
    "$HERE/test/com/hyv/excelviewer/RecentListTest.java" \
    "$HERE/test/com/hyv/excelviewer/RecentMenuTest.java" \
    "$HERE/test/com/hyv/excelviewer/RecentAccessTest.java" \
    "$HERE/test/com/hyv/excelviewer/RecentRelinkTest.java" \
    "$HERE/test/com/hyv/excelviewer/RecentCopiesTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/XlsxTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/ValueDisplayTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/ScreenLooksTest.java" \
    "$HERE/test/com/hyv/excelviewer/OpenChoiceTest.java" \
    "$HERE/test/com/hyv/excelviewer/EditHistoryTest.java" \
    "$HERE/test/com/hyv/excelviewer/SelectionEditTest.java" \
    "$HERE/test/com/hyv/excelviewer/GridZoomTest.java" \
    "$HERE/test/com/hyv/excelviewer/SelectionFillTest.java" \
    "$HERE/test/com/hyv/excelviewer/ViewModeTest.java" \
    "$HERE/test/com/hyv/excelviewer/ViewModeBackTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/ViewHelpersTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/StyleFromFileTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/CellSearchTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/CellReplaceTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/CellCopyTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/PhoneViewTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/EmptySheetTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/StandardFilesTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/RowVisibilityTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/DateCellsTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/SheetSwitchTest.java" \
    "$HERE/test/com/hyv/excelviewer/IconsTest.java" \
    "$HERE/test/com/hyv/excelviewer/BarButtonsTest.java" \
    "$HERE/test/com/hyv/excelviewer/SheetTabsTest.java" \
    "$HERE/test/com/hyv/excelviewer/ShareFileTest.java" \
    "$HERE/test/com/hyv/excelviewer/PdfExportTest.java" \
    "$HERE/test/com/hyv/excelviewer/RedrawRuleTest.java" \
    "$HERE/test/com/hyv/excelviewer/GridSizeTest.java" \
    "$HERE/test/com/hyv/excelviewer/ViewInfoTest.java" \
    "$HERE/test/com/hyv/excelviewer/ToolsPanelTest.java" \
    "$HERE/test/com/hyv/excelviewer/DarkModeTest.java" \
    "$HERE/test/com/hyv/excelviewer/PhoneFitTest.java" \
    "$HERE/test/com/hyv/excelviewer/AllOptionsTest.java" \
    "$HERE/test/com/hyv/excelviewer/FushaScanTest.java" \
    "$HERE/test/com/hyv/excelviewer/FileKindTest.java" \
    "$HERE/test/com/hyv/excelviewer/TypeIconTest.java" \
    "$HERE/test/com/hyv/excelviewer/ResizeTest.java" \
    "$HERE/test/com/hyv/excelviewer/ManifestPermissionsTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/FitViewTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/ViewPathTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/ViewScaleTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/TypedInputTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/WesternDigitsTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/StyleEditTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/FontEditTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/SortTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/HardeningTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/HardeningMoreTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/SumRangeTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/ColumnFilterTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/NamedRangeTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/DuplicatesTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/ScreenLooksMoreTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/NotesLinksTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/ScriptLookTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/SheetPicturesTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/SheetTextTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/RangeStatsTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/ScreenPresetTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/SheetMoveTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/SheetRulesTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/SheetPivotTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/FormulaFilesTest.java" \
    "$HERE/test/com/hyv/excelviewer/xlsx/LockedFilesTest.java" \
    "$HERE/test/com/hyv/excelviewer/docx/DocxReaderTest.java" \
    "$HERE/test/com/hyv/excelviewer/docx/DocxEditTest.java" \
    "$HERE/test/com/hyv/excelviewer/docx/DocxEditStyleTest.java" \
    "$HERE/test/com/hyv/excelviewer/docx/DocxEditSelectionTest.java" \
    "$HERE/test/com/hyv/excelviewer/docx/DocxEditHomeTest.java" \
    "$HERE/test/com/hyv/excelviewer/docx/DocxPictureTest.java" \
    "$HERE/test/com/hyv/excelviewer/docx/DocxImageReadTest.java" \
    "$HERE/test/com/hyv/excelviewer/docx/WordFormatTest.java" \
    "$HERE/test/com/hyv/excelviewer/docx/DocxLayoutTest.java" \
    "$HERE/test/com/hyv/excelviewer/docx/DocxFormatTest.java" \
    "$HERE/test/com/hyv/excelviewer/docx/DocxFindTest.java" \
    "$HERE/test/com/hyv/excelviewer/WordLayoutTest.java" \
    "$HERE/test/com/hyv/excelviewer/WordPaperTest.java" \
    "$HERE/test/com/hyv/excelviewer/ListNumbersTest.java" \
    "$HERE/test/com/hyv/excelviewer/OfficeFormatsTest.java"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.XlsxTest \
    "$HERE/test-data/sample.xlsx" "$OUT/roundtrip.xlsx"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.OpenChoiceTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.WordLayoutTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.WordPaperTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.WordDirectionTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.WordCaretTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.WordBarTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.WordFitTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.WordMenuTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.WordTextSelectTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.ListNumbersTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.docx.DocxLayoutTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.ValueDisplayTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.ScreenLooksTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.EditHistoryTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.SelectionEditTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.GridZoomTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.SelectionFillTest "$HERE/test-data/sample.xlsx"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.ViewModeTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.ViewModeBackTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.ViewHelpersTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.StyleFromFileTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.RecentListTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.RecentMenuTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.RecentAccessTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.RecentRelinkTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.RecentCopiesTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.CellSearchTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.CellReplaceTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.CellCopyTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.PhoneViewTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.EmptySheetTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.StandardFilesTest "$HERE/test-data/standard"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.IconsTest "$HERE"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.RowVisibilityTest "$HERE/test-data/standard"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.DateCellsTest "$HERE/test-data/standard"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.SheetSwitchTest "$HERE/test-data/standard"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.MenuTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.DarkModeTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.FitViewTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.RedrawRuleTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.GridSizeTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.ViewInfoTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.ToolsPanelTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.PhoneFitTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.AllOptionsTest "$HERE/test-data/sample.xlsx" "$HERE/test-data/standard"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.FushaScanTest "$HERE"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.FileKindTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.TypeIconTest "$HERE"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.ResizeTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.ViewPathTest "$HERE/test-data/sample.xlsx" "$HERE/test-data/standard"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.ViewScaleTest "$HERE/test-data/sample.xlsx" "$HERE/test-data/standard"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.BarButtonsTest "$HERE"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.SheetTabsTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.ShareFileTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.PdfExportTest "$HERE/test-data/sample.xlsx"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.TypedInputTest "$HERE/test-data/sample.xlsx"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.WesternDigitsTest "$HERE/test-data/sample.xlsx"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.StyleEditTest "$HERE/test-data/sample.xlsx"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.FontEditTest "$HERE/test-data/sample.xlsx"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.SortTest "$HERE/test-data/sample.xlsx"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.HardeningTest "$HERE/test-data/sample.xlsx"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.HardeningMoreTest "$HERE/test-data/sample.xlsx"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.SumRangeTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.ColumnFilterTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.NamedRangeTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.DuplicatesTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.ScreenLooksMoreTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.NotesLinksTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.ScriptLookTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.SheetPicturesTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.SheetTextTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.RangeStatsTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.ScreenPresetTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.SheetMoveTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.SheetRulesTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.SheetPivotTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.ManifestPermissionsTest "$HERE"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.FormulaFilesTest "$HERE/test-data/tests"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.xlsx.LockedFilesTest "$HERE/test-data/tests"
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.docx.DocxReaderTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.docx.DocxEditTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.docx.DocxEditStyleTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.docx.DocxEditSelectionTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.docx.DocxEditHomeTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.docx.DocxPictureTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.docx.DocxImageReadTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.docx.WordFormatTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.docx.DocxFormatTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.docx.DocxFindTest
"$JDK/bin/java" -cp "$OUT" com.hyv.excelviewer.OfficeFormatsTest "$HERE"
