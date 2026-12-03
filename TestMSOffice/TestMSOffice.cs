using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;

using Adapter.Office;
using UiaAdapter.ComRuntime;

public static class TestMSOffice {

    [STAThread]
    public static void Main(string[] args) {
        TestRunner(true);
        Console.WriteLine();
        TestRunner(false);
    }

    public static void TestRunner(bool isStatic) {
        string suffix = isStatic ? " [Static]" : " [LateInvoke]";

        Tests.ExecuteTest($"MS Excel{suffix}", () => Adapter.Office.Excel.ExcelTests.RunTest(isStatic), $"MS Excel{suffix}");
        Tests.ExecuteTest($"MS Access{suffix}", () => Adapter.Office.Access.AccessTests.RunTest(isStatic), $"MS Access{suffix}");
        Tests.ExecuteTest($"MS Outlook{suffix}", () => Adapter.Office.Outlook.OutlookTests.RunTest(isStatic), $"MS Outlook{suffix}");
        Tests.ExecuteTest($"MS Word{suffix}", () => Adapter.Office.Word.WordTests.RunTest(isStatic), $"MS Word{suffix}");
        Tests.ExecuteTest($"MS PowerPoint{suffix}", () => Adapter.Office.PowerPoint.PowerPointTests.RunTest(isStatic), $"MS PowerPoint{suffix}");
    }


}

// =========================================================================
// 1. ADVANCED MS WORD TESTS
// =========================================================================
namespace Adapter.Office.Word {
    public static class WordTests {
        public static void RunTest(bool isStatic) {
            var app = TestLog.Measure("Application.Create (Word.Application)", () => new Application());
            Console.Write("Started... ");
            app.ComBehavior?.InvokeType = isStatic ? InvokeMode.Static : InvokeMode.Late;
            app.Visible = true;

            string tempFile = Path.Combine(Path.GetTempPath(), $"UIAGenTest_Word_{Guid.NewGuid():N}.docx");

            try {
                Document doc = app.Documents.Add();

                // 1. Heading and section style formatting
                Paragraph p1 = doc.Content.Paragraphs.Add();
                p1.Range.Text = "Extended UIAGen Analysis Report";
                p1.Range.Font.Bold = 1;
                p1.Range.Font.Size = 20;
                p1.Range.Font.Name = "Arial";
                p1.Format.SpaceAfter = 12;

                Bookmark bookmark = doc.Bookmarks.Add("UiaTestBookmark", p1.Range);

                // 2. Verify native enumeration of FontNames
                int fontCount = 0;
                foreach (string fontName in app.FontNames) {
                    if (!string.IsNullOrEmpty(fontName))
                        fontCount++;
                    if (fontCount >= 5)
                        break;
                }
                if (fontCount == 0)
                    throw new Exception("The FontNames collection is empty.");

                // 3. Add a formatted 3x3 table with a header and styled borders
                Range tableRange = doc.Paragraphs.Add().Range;
                Table table = doc.Tables.Add(tableRange, 3, 3);

                string[] headers = { "ID", "Module Name", "Status" };
                for (int col = 1; col <= 3; col++) {
                    Cell cell = table.Cell(1, col);
                    cell.Range.Text = headers[col - 1];
                    cell.Range.Font.Bold = 1;
                    cell.Shading.BackgroundPatternColor = WdColor.wdColorGray15;
                }

                table.Cell(2, 1).Range.Text = "001";
                table.Cell(2, 2).Range.Text = "Core Engine Dynamic Core";
                table.Cell(2, 3).Range.Text = "Active";

                table.Cell(3, 1).Range.Text = "002";
                table.Cell(3, 2).Range.Text = "LateInvoking Fallback Router";
                table.Cell(3, 3).Range.Text = "Verification";

                TestTableStructureAndIteration(table);

                // 4. Add a header and footer to the document section
                Section section = doc.Sections[1];
                HeaderFooter header = section.Headers[WdHeaderFooterIndex.wdHeaderFooterPrimary];
                header.Range.Text = "CONFIDENTIAL // UIA INTEGRATION TESTING";
                header.Range.Font.Size = 8;
                header.Range.Font.Italic = 1;

                HeaderFooter footer = section.Footers[WdHeaderFooterIndex.wdHeaderFooterPrimary];
                footer.Range.Text = "Generated automatically by the .NET 10 Adapter API";
                footer.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphRight;

                TestBookmarksAndFindReplace(doc);
                TestParagraphsAndSubRanges(doc);

                // WORD TEST 4: Hyperlinks, Comments, Bullets, Textbox & PageSetup
                TestHyperlinksCommentsAndShapes(doc);

                if (doc.Words.Count < 5) {
                    throw new Exception($"Expected at least 5 words in the document, found {doc.Words.Count}.");
                }

                if (app.Documents.Count > 0) {
                    Document active = app.ActiveDocument;
                    if (active.Tables.Count != 1)
                        throw new Exception("The active document does not contain exactly one table.");
                }

                // WORD TEST 5: Styles, ContentControls, Cell.Merge, DocumentProperties, Fields, WordOpenXML & Long Unicode BSTR
                TestAdvancedWordFeatures(doc);

                doc.SaveAs2(FileName: tempFile);
                TestLog.Measure("Document.Close", () => doc.Close(WdSaveOptions.wdDoNotSaveChanges));
            }
            finally {
                Console.Write("Quit... ");
                TestLog.Measure("Application.Quit", () => app.Quit(WdSaveOptions.wdDoNotSaveChanges));
                if (File.Exists(tempFile))
                    File.Delete(tempFile);
            }
        }

        private static void TestTableStructureAndIteration(Table table) {
            if (table.Rows.Count != 3 || table.Columns.Count != 3) {
                throw new Exception("The Word table does not have the expected dimensions.");
            }

            int iteratedCells = 0;
            foreach (Row row in table.Rows) {
                foreach (Cell cell in row.Cells) {
                    if (cell.Range != null) {
                        iteratedCells++;
                    }
                }
            }

            if (iteratedCells != 9) {
                throw new Exception($"Expected to enumerate 9 cells, found {iteratedCells}.");
            }
        }

        private static void TestBookmarksAndFindReplace(Document doc) {
            Paragraph p = doc.Paragraphs.Add();
            p.Range.Text = "Text containing the bookmarked TARGET_KEYWORD to replace.";

            Bookmark bm = doc.Bookmarks.Add("UiaTestBookmark", p.Range);
            if (doc.Bookmarks.Count == 0 || !doc.Bookmarks.Exists("UiaTestBookmark")) {
                throw new Exception("Failed to create or verify the bookmark.");
            }

            Range searchRange = doc.Content;
            searchRange.Find.Execute(
                FindText: "TARGET_KEYWORD",
                ReplaceWith: "REPLACED_SUCCESSFULLY",
                Replace: WdReplace.wdReplaceAll
            );

            if (!doc.Content.Text.Contains("REPLACED_SUCCESSFULLY")) {
                throw new Exception("Find & Replace failed in Microsoft Word.");
            }
        }

        private static void TestParagraphsAndSubRanges(Document doc) {
            int initialCount = doc.Paragraphs.Count;
            Paragraph newP = doc.Paragraphs.Add();
            newP.Range.Text = "Sample paragraph for verifying subranges.";
            newP.Range.Font.Underline = WdUnderline.wdUnderlineSingle;

            if (doc.Paragraphs.Count < initialCount) {
                throw new Exception("The Paragraphs collection count decreased unexpectedly.");
            }

            Range subRange = doc.Range(newP.Range.Start, newP.Range.Start + 6);
            if (subRange.Text != "Sample") {
                throw new Exception($"The subrange did not match. Got '{subRange.Text}'.");
            }
        }

        private static void TestHyperlinksCommentsAndShapes(Document doc) {
            // Bulleted list
            Paragraph bulletP = doc.Paragraphs.Add();
            bulletP.Range.Text = "Verification Point Alpha";
            bulletP.Range.ListFormat.ApplyBulletDefault();

            // Hyperlink
            Paragraph linkP = doc.Paragraphs.Add();
            linkP.Range.Text = "Documentation Link";
            doc.Hyperlinks.Add(Anchor: linkP.Range, Address: "https://example.com/uia-docs");
            if (doc.Hyperlinks.Count < 1) {
                throw new Exception("Failed to add Hyperlink in Word.");
            }

            // Comment
            Comment comment = doc.Comments.Add(Range: bulletP.Range, Text: "Verified by UiaAdapter integration suite.");
            if (doc.Comments.Count < 1 || !comment.Range.Text.Contains("Verified")) {
                throw new Exception("Failed to add or read Word Comment.");
            }

            // Floating Textbox Shape
            Shape textBox = doc.Shapes.AddTextbox(
                Orientation: Office.MsoTextOrientation.msoTextOrientationHorizontal,
                Left: 50, Top: 400, Width: 250, Height: 60
            );
            textBox.TextFrame.TextRange.Text = "Floating Callout Box";
            if (doc.Shapes.Count < 1) {
                throw new Exception("Word Shapes collection is empty after AddTextbox.");
            }

            // PageSetup margins
            doc.PageSetup.TopMargin = 54f;
            if (Math.Abs(doc.PageSetup.TopMargin - 54f) > 0.1f) {
                throw new Exception("Word PageSetup.TopMargin did not retain the assigned value.");
            }
        }

        private static void TestAdvancedWordFeatures(Document doc) {
            // 1. Style assignment (VARIANT / PROPERTYPUTREF)
            Paragraph styledP = doc.Paragraphs.Add();
            styledP.Range.Text = "Architecture Section";
            styledP.Range.Style = doc.Styles[WdBuiltinStyle.wdStyleHeading1];

            // 2. ContentControls + SelectContentControlsByTag
            Paragraph ccP = doc.Paragraphs.Add();
            ContentControl cc = doc.ContentControls.Add(WdContentControlType.wdContentControlText, ccP.Range);
            cc.Title = "AdapterStatus";
            cc.Tag = "UIA_CC_STATUS";
            cc.Range.Text = "Operational";

            ContentControls matched = doc.SelectContentControlsByTag("UIA_CC_STATUS");
            if (matched.Count != 1 || matched[1].Range.Text != "Operational") {
                throw new Exception("Word ContentControl or SelectContentControlsByTag failed.");
            }

            // 3. Table Cell.Merge (passing COM object as argument)
            Range tblRange = doc.Paragraphs.Add().Range;
            Table tbl = doc.Tables.Add(tblRange, 2, 2);
            tbl.Borders.Enable = 1;
            tbl.Cell(2, 1).Merge(tbl.Cell(2, 2));
            if (tbl.Rows[2].Cells.Count != 1) {
                throw new Exception("Word Table Cell.Merge did not merge row 2 into 1 cell.");
            }

            // 4. BuiltInDocumentProperties + Fields + Statistics + Large BSTR
            var documentProperties = doc.BuiltInDocumentProperties.As<Office.DocumentProperties>();
            string? authorValue = documentProperties["Author"].Value as string;
            authorValue = $"{authorValue} (sic!)";
            documentProperties["Author"].Value = authorValue;
            if (documentProperties["Author"].Value as string != authorValue) {
                throw new Exception("Word BuiltInDocumentProperties round-trip failed.");
            }

            Paragraph fldP = doc.Paragraphs.Add();
            doc.Fields.Add(Range: fldP.Range, Type: WdFieldType.wdFieldPage);
            if (doc.Fields.Count < 1 || doc.ComputeStatistics(WdStatistic.wdStatisticWords) < 5) {
                throw new Exception("Word Fields.Add or ComputeStatistics failed.");
            }

            string ooxml = doc.Content.WordOpenXML;
            if (string.IsNullOrEmpty(ooxml) || !ooxml.Contains("Operational")) {
                throw new Exception("Word Content.WordOpenXML failed to return large BSTR.");
            }

            // 5. Long Unicode + Emoji BSTR (> 100 KB)
            string longText = new string('A', 100_000) + "_Zażółć_🚀";
            Paragraph longP = doc.Paragraphs.Add();
            longP.Range.Text = longText;
            if (!longP.Range.Text.Contains("_Zażółć_🚀")) {
                throw new Exception("Word long Unicode BSTR round-trip failed.");
            }
        }
    }
}

// =========================================================================
// 2. ADVANCED MS EXCEL TESTS
// =========================================================================
namespace Adapter.Office.Excel {
    public static class ExcelTests {
        public static void RunTest(bool isStatic) {
            var app = TestLog.Measure("Application.Create (Excel.Application)", () => new Application());
            Console.Write("Started... ");
            app.ComBehavior?.InvokeType = isStatic ? InvokeMode.Static : InvokeMode.Late;

            app.Visible = false;
            app.DisplayAlerts = false;

            string tempFile = Path.Combine(Path.GetTempPath(), $"UiaTest_Excel_{Guid.NewGuid():N}.xlsx");

            try {
                Workbook wb = app.Workbooks.Add();
                Worksheet ws = (Worksheet)wb.Worksheets[1];
                ws.Name = "Financial Report";

                // 1. Column headers
                ws.Cells[1, 1].Value = "Category";
                ws.Cells[1, 2].Value = "Q1 Revenue";
                ws.Cells[1, 3].Value = "Q2 Revenue";
                ws.Cells[1, 4].Value = "Annual Total";

                // 2. Enter the business data matrix
                object[,] dataMatrix = new object[,] {
                    { "Cloud Services", 12000.50, 15000.75 },
                    { "On-Premises Licenses", 8500.00, 7200.00 },
                    { "DevOps Support", 4300.20, 5100.40 }
                };

                for (int r = 0; r < dataMatrix.GetLength(0); r++) {
                    int excelRow = r + 2;
                    ws.Cells[excelRow, 1].Value = dataMatrix[r, 0];
                    ws.Cells[excelRow, 2].Value = dataMatrix[r, 1];
                    ws.Cells[excelRow, 3].Value = dataMatrix[r, 2];
                    ws.Cells[excelRow, 4].Formula = $"=SUM(B{excelRow}:C{excelRow})";
                }

                // 3. Grand total row
                int totalRow = 5;
                ws.Cells[totalRow, 1].Value = "TOTAL";
                ws.Cells[totalRow, 2].Formula = "=SUM(B2:B4)";
                ws.Cells[totalRow, 3].Formula = "=SUM(C2:C4)";
                ws.Cells[totalRow, 4].Formula = "=SUM(D2:D4)";

                ws.Calculate();
                double totalRevenue = Convert.ToDouble(ws.Cells[totalRow, 4].Value);
                double expectedTotal = 12000.50 + 15000.75 + 8500.00 + 7200.00 + 4300.20 + 5100.40;
                if (Math.Abs(totalRevenue - expectedTotal) > 0.01) {
                    throw new Exception($"Excel calculation failed. Expected {expectedTotal}, got {totalRevenue}.");
                }

                // 4. Advanced range formatting
                Range headerRange = ws.Range("A1", "D1");
                headerRange.Font.Bold = true;
                headerRange.Interior.Color = 0x4F81BD;
                headerRange.Font.Color = 0xFFFFFF;

                Range totalRange = ws.Range($"A{totalRow}", $"D{totalRow}");
                totalRange.Font.Bold = true;
                totalRange.Borders[XlBordersIndex.xlEdgeTop].LineStyle = XlLineStyle.xlContinuous;
                totalRange.Borders[XlBordersIndex.xlEdgeBottom].LineStyle = XlLineStyle.xlDouble;
                ws.Columns["A:D"].AutoFit();

                TestBulkMatrixAndDualIndexers(app, ws);

                // EXCEL TEST 3: Comments, Sorting & Embedded Chart
                TestNamedRangesCommentsSortAndChart(wb, ws);

                // EXCEL TEST 4: Named Ranges, Find (hit & miss), FormatConditions, Validation, AutoFilter, Merge, VT_DATE, VT_ERROR, Unicode, Decimal & 500x10 Matrix
                TestAdvancedExcelFeatures(app, wb, ws);

                // 5. Add a second worksheet and test the collection
                Worksheet wsLogs = (Worksheet)wb.Worksheets.Add(Before: ws);
                wsLogs.Name = "Audit Trail";
                wsLogs.Cells[1, 1].Value = "Event Timestamp";
                wsLogs.Cells[1, 2].Value = "Status Description";
                wsLogs.Cells[2, 1].Value = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                wsLogs.Cells[2, 2].Value = "The system test passed.";

                TestWorksheetsCollectionAndPageSetup(wb, wsLogs);

                wb.SaveAs(Filename: tempFile);
                wb.Close(SaveChanges: false);
            }
            finally {
                Console.Write("Quit... ");
                TestLog.Measure("Application.Quit", () => app.Quit());
                if (File.Exists(tempFile))
                    File.Delete(tempFile);
            }
        }

        private static void TestBulkMatrixAndDualIndexers(Application app, Worksheet ws) {
            object[,] matrixInput = new object[,] {
                { "M1", 100 },
                { "M2", 200 }
            };

            Range targetRange = ws.Range("A10", "B11");
            targetRange.Value = matrixInput;

            object matrixOutputRaw = targetRange.Value;
            if (matrixOutputRaw is not object[,] matrixOutput ||
                matrixOutput.GetLength(0) != 2 || matrixOutput.GetLength(1) != 2 ||
                Convert.ToString(matrixOutput[0, 0]) != "M1" || Convert.ToInt32(matrixOutput[1, 1]) != 200) {
                throw new Exception("The two-dimensional SAFEARRAY(VT_VARIANT) round trip through Excel Range.Value failed.");
            }

            object cellVal1 = targetRange.Item(1, 1).Value;
            object cellVal2 = targetRange.Item(2, 2).Value;
            if (Convert.ToString(cellVal1) != "M1" || Convert.ToInt32(cellVal2) != 200) {
                throw new Exception("Failed to read through Excel's two-argument .Item(row, col) indexer.");
            }

            Range numRange = ws.Range("B10", "B11");
            string thousandSep = app.ThousandsSeparator;
            string decimalSep = app.DecimalSeparator;
            numRange.NumberFormat = $"#{thousandSep}##0{decimalSep}00 \"PLN\"";
        }

        private static void TestNamedRangesCommentsSortAndChart(Workbook wb, Worksheet ws) {
            // Cell Comment
            Range commentedCell = ws.Cells[2, 1];
            Comment note = commentedCell.AddComment("Primary cloud revenue stream");
            if (!note.Text().Contains("cloud revenue")) {
                throw new Exception("Excel cell Comment text mismatch.");
            }

            // Sort data rows A2:D4 descending by Q1 Revenue (Column B)
            Range sortData = ws.Range("A2", "D4");
            var wsRange = ws.Range("B2");
            sortData.Sort(Key1: wsRange, Order1: XlSortOrder.xlDescending, Header: XlYesNoGuess.xlNo);
            if (Convert.ToString(ws.Cells[2, 1].Value) != "Cloud Services") {
                throw new Exception("Excel Range.Sort did not place highest Q1 Revenue first.");
            }

            // Embedded Chart via ChartObjects
            ChartObjects chartObjects = (ChartObjects)ws.ChartObjects();
            ChartObject chartObj = chartObjects.Add(Left: 320, Top: 10, Width: 400, Height: 240);
            Chart chart = chartObj.Chart;
            chart.ChartType = XlChartType.xlColumnClustered;
            chart.SetSourceData(Source: ws.Range("A1", "C4"));
            chart.HasTitle = true;
            chart.ChartTitle.Text = "Q1 vs Q2 Revenue";

            if (chartObjects.Count != 1 || ws.UsedRange.Rows.Count < 11) {
                throw new Exception("Excel ChartObjects or UsedRange verification failed.");
            }
        }

        private static void TestAdvancedExcelFeatures(Application app, Workbook wb, Worksheet ws) {
            // 1. Named Range
            wb.Names.Add(Name: "RevenueData", RefersTo: $"='{ws.Name}'!$A$1:$D$4");
            Range namedRange = ws.Range("RevenueData");
            if (namedRange.Rows.Count != 4 || namedRange.Columns.Count != 4) {
                throw new Exception("Named Range 'RevenueData' did not resolve to 4x4.");
            }

            // 2. Range.Find (hit + miss returning null/empty ComProxy)
            Range found = ws.Range("A1", "D11").Find(
                What: "DevOps Support",
                LookIn: XlFindLookIn.xlValues,
                LookAt: XlLookAt.xlWhole
            );
            if (found == null || Convert.ToString(found.Value) != "DevOps Support") {
                throw new Exception("Excel Range.Find did not locate expected cell.");
            }

            Range notFound = ws.Range("A1", "D11").Find(What: "NON_EXISTENT_KEY_999");
            if (notFound != null) {
                throw new Exception("Excel Range.Find should return null/empty ComProxy when not found.");
            }

            // 3. Conditional Formatting & Data Validation
            Range fmtRange = ws.Range("B2", "C4");
            FormatCondition fc = (FormatCondition)fmtRange.FormatConditions.Add(
                Type: XlFormatConditionType.xlCellValue,
                Operator: XlFormatConditionOperator.xlGreater,
                Formula1: "10000"
            );
            fc.Interior.Color = 0xC6EFCE;

            Range valCell = ws.Range("E2");
            valCell.Validation.Add(
                Type: XlDVType.xlValidateList,
                AlertStyle: XlDVAlertStyle.xlValidAlertStop,
                Operator: XlFormatConditionOperator.xlBetween,
                Formula1: "OK,WARN,FAIL"
            );
            valCell.Value = "OK";

            ws.Range("A1", "D4").AutoFilter(Field: 1, Criteria1: "Cloud Services");
            ws.AutoFilterMode = false;

            // 4. Merge / UnMerge & VT_DATE round-trip
            Range mergeArea = ws.Range("A13", "B13");
            mergeArea.Merge();
            if (!Convert.ToBoolean(mergeArea.MergeCells)) {
                throw new Exception("Excel Range.Merge failed.");
            }
            mergeArea.UnMerge();

            DateTime expectedDt = new DateTime(2026, 11, 6, 14, 30, 0);
            ws.Cells[14, 1].Value = expectedDt;
            DateTime actualDt = Convert.ToDateTime(ws.Cells[14, 1].Value);
            if (Math.Abs((actualDt - expectedDt).TotalSeconds) > 1.0) {
                throw new Exception($"Excel VT_DATE round-trip failed. Expected {expectedDt}, got {actualDt}.");
            }

            // 5. WorksheetFunction
            ws.Range("B2").Value2 = 12000.50;
            ws.Range("B3").Value2 = 8500.00;
            ws.Range("B4").Value2 = 12000.50;
            double avg = app.WorksheetFunction.Average(ws.Range("B2", "B4"));
            if (avg <= 0) {
                throw new Exception("Excel WorksheetFunction.Average returned invalid value.");
            }

            // 6. Formula Error (VT_ERROR), Unicode/Emoji BSTR, Decimal & Large 500x10 2D SAFEARRAY
            ws.Cells[20, 1].Formula = "=1/0";
            ws.Calculate();
            object errVal = ws.Cells[20, 1].Value;
            if (errVal is not int errCode || errCode == 0) {
                throw new Exception("Excel VT_ERROR (#DIV/0!) did not return expected error code.");
            }

            string unicodePayload = "Zażółć gęślą jaźń 日本語テスト 🚀🔥";
            ws.Cells[21, 1].Value = unicodePayload;
            ws.Cells[21, 2].Value = 123456789.1234m;
            if (Convert.ToString(ws.Cells[21, 1].Value) != unicodePayload) {
                throw new Exception("Excel Unicode/Emoji BSTR round-trip failed.");
            }
            if (Math.Abs(Convert.ToDecimal(ws.Cells[21, 2].Value) - 123456789.1234m) > 0.0001m) {
                throw new Exception("Excel decimal round-trip failed.");
            }

            object[,] bigMatrix = new object[500, 10];
            for (int r = 0; r < 500; r++) {
                for (int c = 0; c < 10; c++) {
                    bigMatrix[r, c] = (c % 3) switch {
                        0 => $"Row_{r}_Col_{c}",
                        1 => r * 1.25 + c,
                        _ => (r + c) % 2 == 0
                    };
                }
            }
            Range bigRange = ws.Range("F1", "O500");
            bigRange.Value = bigMatrix;
            object[,] bigOut = (object[,])bigRange.Value;
            if (bigOut.GetLength(0) != 500 || bigOut.GetLength(1) != 10 ||
                Convert.ToString(bigOut[499, 0]) != "Row_499_Col_0") {
                throw new Exception("Excel large 500x10 2D SAFEARRAY round-trip failed.");
            }
        }

        private static void TestWorksheetsCollectionAndPageSetup(Workbook wb, Worksheet wsLogs) {
            if (wb.Worksheets.Count < 2) {
                throw new Exception("The Worksheets collection contains fewer than two worksheets.");
            }

            Worksheet sheetByName = wb.Worksheets["Audit Trail"];
            Worksheet sheetByIndex = wb.Worksheets[1];

            if (sheetByName.Name != wsLogs.Name || string.IsNullOrEmpty(sheetByIndex.Name)) {
                throw new Exception("Worksheet lookup by name or index failed.");
            }

            int sheetCount = 0;
            foreach (Worksheet sheet in wb.Worksheets) {
                if (!string.IsNullOrEmpty(sheet.Name)) {
                    sheetCount++;
                }
            }

            if (sheetCount != wb.Worksheets.Count) {
                throw new Exception("The number of worksheets enumerated does not match Worksheets.Count.");
            }

            wsLogs.PageSetup.Orientation = XlPageOrientation.xlLandscape;
        }
    }
}

// =========================================================================
// 3. ADVANCED MS POWERPOINT TESTS
// =========================================================================
namespace Adapter.Office.PowerPoint {
    public static class PowerPointTests {
        public static void RunTest(bool isStatic) {
            var app = TestLog.Measure("Application.Create (PowerPoint.Application)", () => new Application());
            Console.Write("Started... ");
            app.ComBehavior?.InvokeType = isStatic ? InvokeMode.Static : InvokeMode.Late;

            app.Visible = Office.MsoTriState.msoTrue;
            app.WindowState = PpWindowState.ppWindowMinimized;

            string tempFile = Path.Combine(Path.GetTempPath(), $"UiaTest_PPT_{Guid.NewGuid():N}.pptx");
            string tempPng = Path.Combine(Path.GetTempPath(), $"UiaTest_PPT_{Guid.NewGuid():N}.png");

            try {
                Presentation pres = app.Presentations.Add(Office.MsoTriState.msoTrue);

                // SLIDE 1: Title + Speaker Notes + Tags + Slide Export
                Slide slide1 = pres.Slides.Add(1, PpSlideLayout.ppLayoutTitle);
                slide1.Shapes[1].TextFrame.TextRange.Text = "UiaAdapter System Architecture";
                slide1.Shapes[2].TextFrame.TextRange.Text = "Advanced Visual Verification of COM Structures and the .NET 10 Engine";

                // POWERPOINT TEST 3: Speaker Notes, Tags & Slide Export
                slide1.NotesPage.Shapes.Placeholders[2].TextFrame.TextRange.Text = "Presenter Note: Highlight Zero-Allocation AOT interop.";
                slide1.Tags.Add("BuildFlavor", "Net10AOT");
                if (slide1.Tags["BuildFlavor"] != "Net10AOT") {
                    throw new Exception("PowerPoint Slide.Tags failed to store/retrieve tag.");
                }

                // SLIDE 2: Complex geometry, colors, and shape grouping
                Slide slide2 = pres.Slides.Add(2, PpSlideLayout.ppLayoutBlank);

                List<string> shapeIndices = new List<string>();
                for (int i = 0; i < 4; i++) {
                    Shape processBlock = slide2.Shapes.AddShape(
                        Office.MsoAutoShapeType.msoShapeChevron,
                        Left: 50 + (i * 120), Top: 80, Width: 110, Height: 60
                    );
                    processBlock.Name = $"Step_Node_{i}";
                    processBlock.Fill.ForeColor.RGB = (i % 2 == 0) ? 0x2C3E50 : 0x18BC9C;
                    processBlock.Fill.Transparency = 0.1f;
                    processBlock.Line.ForeColor.RGB = 0xFFFFFF;
                    processBlock.Line.Weight = 2.0f;

                    processBlock.TextFrame.TextRange.Text = $"Step {i + 1}\nStatus OK";
                    processBlock.TextFrame.TextRange.Font.Size = 11;
                    processBlock.TextFrame.TextRange.Font.Name = "Segoe UI";

                    shapeIndices.Add(processBlock.Name);
                }

                string[] shapeArray = shapeIndices.ToArray();
                ShapeRange groupedShapes = slide2.Shapes.Range(shapeArray);
                if (groupedShapes.Count != shapeArray.Length) {
                    throw new Exception($"Shapes.Range(SAFEARRAY(BSTR)) returned {groupedShapes.Count} shapes; expected {shapeArray.Length}.");
                }
                Shape finalGroup = groupedShapes.Group();
                if (finalGroup.GroupItems.Count != shapeArray.Length) {
                    throw new Exception($"ShapeRange grouping produced {finalGroup.GroupItems.Count} items; expected {shapeArray.Length}.");
                }
                finalGroup.IncrementLeft(20f);

                // Animation on the grouped shape
                slide2.TimeLine.MainSequence.AddEffect(
                    Shape: finalGroup,
                    effectId: MsoAnimEffect.msoAnimEffectFade,
                    trigger: MsoAnimTriggerType.msoAnimTriggerOnPageClick
                );
                if (slide2.TimeLine.MainSequence.Count < 1) {
                    throw new Exception("PowerPoint TimeLine.MainSequence.AddEffect did not register an animation.");
                }

                TestShapeIterationAndProperties(slide2);

                // SLIDE 3: Dynamic TextRange formatting
                Slide slide3 = pres.Slides.Add(3, PpSlideLayout.ppLayoutBlank);
                Shape logContainer = slide3.Shapes.AddTextbox(Office.MsoTextOrientation.msoTextOrientationHorizontal, Left: 40, Top: 30, Width: 640, Height: 440);
                logContainer.Name = "DiagnosticConsole";

                TextRange tr = logContainer.TextFrame.TextRange;
                tr.Text = "POWERPOINT INTEROP DIAGNOSTIC MONITOR:\n\n";
                tr.Font.Name = "Consolas";
                tr.Font.Size = 13;
                tr.Font.Color.RGB = 0x333333;

                tr.InsertAfter("• [SYSTEM] PowerPoint rendering thread initialization... SUCCESS.\n");
                tr.InsertAfter("• [BENCHMARK] Late-invoking dynamic dispatcher performance:\n");
                tr.InsertAfter(" - Direct reflection calls: 1,200,000 ops/sec\n");
                tr.InsertAfter(" - Memory allocation overhead: 0 bytes (AOT pool)\n");

                tr.Lines(1, 1).Font.Bold = Office.MsoTriState.msoTrue;
                tr.Lines(1, 1).Font.Size = 16;
                tr.Lines(1, 1).Font.Color.RGB = 0xC0392B;

                TextRange foundRange = tr.Find(FindWhat: "SUCCESS");
                while (foundRange != null) {
                    foundRange.Font.Bold = Office.MsoTriState.msoTrue;
                    foundRange.Font.Color.RGB = 0x27AE60;
                    foundRange = tr.Find(FindWhat: "SUCCESS", After: foundRange.Start + foundRange.Length);
                }

                // SLIDE 4: Table object integration
                Slide slide4 = pres.Slides.Add(4, PpSlideLayout.ppLayoutBlank);
                Shape tableShape = slide4.Shapes.AddTable(NumRows: 4, NumColumns: 3, Left: 80, Top: 100, Width: 560, Height: 200);
                Table pptTable = tableShape.Table;

                string[] columnTitles = { "Metric", "Early Invoking", "Dynamic Invoking Fallback" };
                for (int col = 1; col <= 3; col++) {
                    Cell cell = pptTable.Cell(1, col);
                    cell.Shape.TextFrame.TextRange.Text = columnTitles[col - 1];
                    cell.Shape.TextFrame.TextRange.Font.Bold = Office.MsoTriState.msoTrue;
                    cell.Shape.TextFrame.TextRange.Font.Size = 12;
                    cell.Shape.Fill.ForeColor.RGB = 0x2980B9;
                }

                pptTable.Cell(2, 1).Shape.TextFrame.TextRange.Text = "Type Loading Time";
                pptTable.Cell(2, 2).Shape.TextFrame.TextRange.Text = "Immediate";
                pptTable.Cell(2, 3).Shape.TextFrame.TextRange.Text = "Lazy";

                // POWERPOINT TEST 4: Connectors, ActionSettings on regular shapes, Footers, Ungroup & Table Merge
                TestAdvancedPowerPointFeatures(slide2, finalGroup, pptTable);

                // SLIDE 5: Dynamic charts
                Slide slide5 = pres.Slides.Add(5, PpSlideLayout.ppLayoutBlank);
                Shape chartShape = slide5.Shapes.AddChart(Office.XlChartType.xlColumnClustered, Left: 70, Top: 60, Width: 580, Height: 350);
                Chart pptChart = chartShape.Chart;
                var chartData = pptChart.ChartData;

                var excelWorkbook = chartData.Workbook.As<Excel.Workbook>();
                var excelApplication = excelWorkbook.Application;
                excelWorkbook.Close(SaveChanges: false);
                excelApplication.Quit();

                if (pptChart.HasTitle) {
                    pptChart.ChartTitle.Text = "Proxy Performance Overhead Ratio [Lower Is Better]";
                }

                SeriesCollection seriesColl = pptChart.SeriesCollection().As<SeriesCollection>();
                if (seriesColl.Count > 0) {
                    Series series1 = seriesColl.Item(1);
                    series1.Name = "CPU Overhead (%)";
                    series1.Format.Fill.ForeColor.RGB = 0xE67E22;
                }

                TestSlideTransitionsAndDuplication(pres, slide5);

                if (pres.Slides.Count < 5) {
                    throw new Exception($"Expected at least 5 PowerPoint slides, found {pres.Slides.Count}.");
                }

                slide1.Export(FileName: tempPng, FilterName: "PNG");
                if (!File.Exists(tempPng)) {
                    throw new Exception("PowerPoint Slide.Export to PNG did not produce an output file.");
                }

                pres.Slides[2].Layout = PpSlideLayout.ppLayoutObject;
                pres.SaveAs(FileName: tempFile, FileFormat: PpSaveAsFileType.ppSaveAsDefault);
                pres.Saved = Office.MsoTriState.msoTrue; //If changes are already saved (or should be discarded), explicitly mark the presentation as saved before closing
                pres.Close();
            }
            finally {
                Console.Write("Quit... ");
                TestLog.Measure("Application.Quit", () => app.Quit());
                if (File.Exists(tempFile))
                    File.Delete(tempFile);
                if (File.Exists(tempPng))
                    File.Delete(tempPng);
            }
        }

        private static void TestShapeIterationAndProperties(Slide slide) {
            int shapesCount = 0;
            foreach (Shape shp in slide.Shapes) {
                if (shp.Width > 0 && shp.Height > 0) {
                    shapesCount++;
                }
            }

            if (shapesCount == 0) {
                throw new Exception("Native enumeration of PowerPoint Shapes found no shapes with positive dimensions.");
            }
        }

        private static void TestAdvancedPowerPointFeatures(Slide slide, Shape finalGroup, Table pptTable) {
            // 1. Connectors + ActionSettings on non-group shapes
            Shape boxA = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, 50, 220, 100, 50);
            Shape boxB = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, 260, 220, 100, 50);
            Shape conn = slide.Shapes.AddConnector(Office.MsoConnectorType.msoConnectorElbow, 0, 0, 100, 100);

            conn.ConnectorFormat.BeginConnect(boxA, 4);
            conn.ConnectorFormat.EndConnect(boxB, 2);
            conn.RerouteConnections();

            if (conn.ConnectorFormat.BeginConnected != Office.MsoTriState.msoTrue ||
                conn.ConnectorFormat.EndConnected != Office.MsoTriState.msoTrue) {
                throw new Exception("PowerPoint ConnectorFormat.BeginConnect/EndConnect failed.");
            }

            boxA.Rotation = 15f;
            boxA.ZOrder(Office.MsoZOrderCmd.msoBringToFront);

            var clickAction = boxA.ActionSettings[PpMouseActivation.ppMouseClick];
            clickAction.Action = PpActionType.ppActionHyperlink;
            clickAction.Hyperlink.Address = "https://example.com/uia";
            clickAction.Hyperlink.ScreenTip = "UiaDocs";
            if (boxA.ActionSettings[PpMouseActivation.ppMouseClick].Hyperlink.Address != "https://example.com/uia") {
                throw new Exception("PowerPoint ActionSettings Hyperlink failed on standard Shape.");
            }

            // 2. Slide Footer & Ungroup
            slide.HeadersFooters.Footer.Visible = Office.MsoTriState.msoTrue;
            slide.HeadersFooters.Footer.Text = "UiaAdapter Footer";

            ShapeRange ungrouped = finalGroup.Ungroup();
            if (ungrouped.Count < 4) {
                throw new Exception("PowerPoint Shape.Ungroup() returned fewer shapes than expected.");
            }

            // 3. Table Cell.Merge
            pptTable.Cell(4, 1).Merge(pptTable.Cell(4, 2));
        }

        private static void TestSlideTransitionsAndDuplication(Presentation pres, Slide slide) {
            slide.Background.Fill.Solid();
            slide.Background.Fill.ForeColor.RGB = 0xECF0F1;
            slide.SlideShowTransition.EntryEffect = PpEntryEffect.ppEffectFade;

            int initialCount = pres.Slides.Count;
            SlideRange dupSlide = slide.Duplicate();
            if (pres.Slides.Count != initialCount + 1) {
                throw new Exception("Slide.Duplicate() did not increase the slide count by one.");
            }

            dupSlide.MoveTo(1);
        }
    }
}

// =========================================================================
// 4. ADVANCED MS OUTLOOK TESTS
// =========================================================================
namespace Adapter.Office.Outlook {
    public static class OutlookTests {
        public static void RunTest(bool isStatic) {
            var app = TestLog.Measure("Application.Create (Outlook.Application)", () => new Application());
            app.ComBehavior?.InvokeType = isStatic ? InvokeMode.Static : InvokeMode.Late;

            Console.Write("Started... ");
            string tempAttachment = Path.Combine(Path.GetTempPath(), $"UiaOutlookAttach_{Guid.NewGuid():N}.txt");
            try {
                File.WriteAllText(tempAttachment, "UiaAdapter COM Attachment Verification Payload");

                NameSpace ns = TestLog.Measure("Application.GetNamespace (MAPI)", () => app.GetNamespace("MAPI"));
                TestLog.Measure("NameSpace.Logon", () => ns.Logon(Profile: "Outlook", Password: "", ShowDialog: false, NewSession: true));

                // OUTLOOK TEST 3: MAPI Default Folders
                MAPIFolder inbox = ns.GetDefaultFolder(OlDefaultFolders.olFolderInbox);
                if (string.IsNullOrEmpty(inbox.Name)) {
                    throw new System.Exception("Inbox MAPIFolder returned an empty name.");
                }

                // 1. Create a high-priority draft email with attachment & UserProperty
                MailItem mail = (MailItem)app.CreateItem(OlItemType.olMailItem);
                mail.Subject = "[URGENT] Integration-Core Test Environment Health Report";
                mail.To = "dev-ops@example.com; QA-team@example.com";
                mail.CC = "manager@example.com";
                mail.Importance = OlImportance.olImportanceHigh;
                mail.HTMLBody = "<h2>Pipeline Integration Status</h2><p>All COM interop subsystems were successfully mapped.</p>";

                if (mail.CC != "manager@example.com") {
                    throw new System.Exception("The CC field did not retain the expected recipient.");
                }

                mail.Attachments.Add(Source: tempAttachment);
                if (mail.Attachments.Count != 1) {
                    throw new System.Exception("MailItem.Attachments.Add failed.");
                }

                UserProperty prop = mail.UserProperties.Add("UiaCorrelationId", OlUserPropertyType.olText);
                prop.Value = "CORR-2026-NET10";
                if (Convert.ToString(mail.UserProperties["UiaCorrelationId"].Value) != "CORR-2026-NET10") {
                    throw new System.Exception("MailItem.UserProperties failed to retain custom property value.");
                }

                TestMailRecipients(mail);

                // 2. ContactItem
                ContactItem contact = (ContactItem)app.CreateItem(OlItemType.olContactItem);
                contact.FirstName = "Jan";
                contact.LastName = "Kowalski";
                contact.Email1Address = "j.kowalski@firma.pl";
                contact.CompanyName = "UiaAdapter Industries Inc.";
                contact.JobTitle = "Principal Core Architect";

                if (contact.FullName != "Jan Kowalski") {
                    throw new System.Exception("ContactItem.FullName did not match the expected name.");
                }

                TestAppointmentTaskAndNoteItems(app);
                TestAdvancedOutlookMailAndCalendar(ns, mail);

                mail.Close(OlInspectorClose.olDiscard);
                contact.Close(OlInspectorClose.olDiscard);
            }
            finally {
                Console.Write("Dispose... ");
                TestLog.Measure("Application.Dispose", () => app.Dispose());
                if (File.Exists(tempAttachment)) {
                    File.Delete(tempAttachment);
                }
            }
        }

        private static void TestMailRecipients(MailItem mail) {
            mail.Recipients.Add("audit@example.com");
            mail.Recipients.ResolveAll();

            int count = 0;
            foreach (Recipient r in mail.Recipients) {
                if (!string.IsNullOrEmpty(r.Name) || !string.IsNullOrEmpty(r.Address)) {
                    count++;
                }
            }

            if (count < 3) {
                throw new System.Exception($"Expected to enumerate at least 3 recipients, found {count}.");
            }
        }

        private static void TestAppointmentTaskAndNoteItems(Application app) {
            // Recurring AppointmentItem
            var tracker = app.ComBehavior!.Tracker;
            string entryId;

            int cp = tracker.GetCheckPoint();
            try {
                DateTime start = DateTime.Today.AddDays(1).AddHours(10); // pełne minuty (bez sekund/ms z DateTime.Now)
                AppointmentItem appt = (AppointmentItem)app.CreateItem(OlItemType.olAppointmentItem);
                appt.Subject = "UiaAdapter .NET 10 Architecture Review";
                appt.Start = start;
                appt.End = start.AddHours(1);
                appt.Location = "Microsoft Teams / Conference Room";
                appt.ReminderSet = true;
                appt.ReminderMinutesBeforeStart = 15;
                appt.BusyStatus = OlBusyStatus.olBusy;

                RecurrencePattern pattern = appt.GetRecurrencePattern();
                pattern.RecurrenceType = OlRecurrenceType.olRecursWeekly;
                pattern.Occurrences = 3;
                appt.Save();

                if (appt.ReminderMinutesBeforeStart != 15 || !appt.IsRecurring)
                    throw new System.Exception("The recurring appointment properties were not set properly.");

                entryId = appt.EntryID;

                // Recurrence Exception (modify single occurrence)
                DateTime occDate = ((DateTime)pattern.PatternStartDate).Date + ((DateTime)pattern.StartTime).TimeOfDay;
                AppointmentItem occ = pattern.GetOccurrence(occDate);
                occ.Subject = "Modified Occurrence";
                occ.Save();
            }
            finally {
                // Zwalnia wszystkie tymczasowe referencje COM (occ, pattern, appt) w kolejności LIFO
                tracker.MoveCheckPoint(cp);
            }

            // Ponowne pobranie świeżego obiektu ze sklepu Outlooka
            AppointmentItem freshAppt = (AppointmentItem)app.Session.GetItemFromID(entryId);
            RecurrencePattern freshPattern = freshAppt.GetRecurrencePattern();
            int exceptionsCount = freshPattern.Exceptions.Count; // == 1

            // NoteItem
            NoteItem note = (NoteItem)app.CreateItem(OlItemType.olNoteItem);
            note.Body = "UiaAdapter Outlook NoteItem verification.";
            if (!note.Body.Contains("NoteItem")) {
                throw new System.Exception("NoteItem.Body did not retain assigned text.");
            }
            note.Close(OlInspectorClose.olDiscard);
            note.Dispose();
        }

        private static void TestAdvancedOutlookMailAndCalendar(NameSpace ns, MailItem mail) {
            // 1. NameSpace.CurrentUser & MailItem.PropertyAccessor
            if (string.IsNullOrEmpty(ns.CurrentUser.Name)) {
                throw new System.Exception("Outlook NameSpace.CurrentUser.Name is empty.");
            }

            mail.Categories = "UiaTest";
            const string propUri = "http://schemas.microsoft.com/mapi/string/{00020329-0000-0000-C000-000000000046}/UiaCustomProp";
            mail.PropertyAccessor.SetProperty(propUri, "Val123");
            if (mail.PropertyAccessor.GetProperty(propUri).As<string>() != "Val123") {
                throw new System.Exception("Outlook PropertyAccessor Set/Get failed.");
            }

            // 2. Calendar Items.Restrict & Find (miss -> null)
            MAPIFolder calendar = ns.GetDefaultFolder(OlDefaultFolders.olFolderCalendar);
            Items items = calendar.Items;
            items.IncludeRecurrences = true;
            items.Sort("[Start]");
            Items restricted = items.Restrict("[MessageClass] = 'IPM.Appointment'");
            if (restricted.Count < 0) {
                throw new System.Exception("Outlook Calendar Items.Restrict failed.");
            }

            var missing = items.Find("[Subject] = 'NON_EXISTENT_APPT_999'");
            if (missing != null) {
                throw new System.Exception("Outlook Items.Find should return null/empty ComProxy when not found.");
            }
        }
    }
}

// =========================================================================
// 5. ADVANCED MS ACCESS TESTS
// =========================================================================
namespace Adapter.Office.Access {
    public static class AccessTests {
        public static void RunTest(bool isStatic) {
            var app = TestLog.Measure("Application.Create (Access.Application)", () => new Application());
            app.ComBehavior?.InvokeType = isStatic ? InvokeMode.Static : InvokeMode.Late;

            Console.Write("Started... ");
            app.Visible = true;

            string tempDbPath = Path.Combine(Path.GetTempPath(), $"UiaTest_DB_{Guid.NewGuid():N}.accdb");
            DAO.Database? currentDb = null;
            bool databaseOpen = false;
            try {
                string version = app.Version;
                if (string.IsNullOrEmpty(version)) {
                    throw new Exception("Microsoft Access version metadata is unavailable.");
                }

                app.NewCurrentDatabase(tempDbPath, AcNewDatabaseFormat.acNewDatabaseFormatAccess2007);
                databaseOpen = true;

                currentDb = app.CurrentDb();
                if (currentDb == null) {
                    throw new Exception("The database engine did not initialize the working database file.");
                }

                string createTableSql = @"
                CREATE TABLE ElementyLogistyczne (
                    ID COUNTER PRIMARY KEY,
                    KodProduktu TEXT(50) NOT NULL,
                    Ilosc DOUBLE,
                    DataModyfikacji DATETIME
                );";
                currentDb.Execute(createTableSql);

                currentDb.Execute("INSERT INTO ElementyLogistyczne (KodProduktu, Ilosc, DataModyfikacji) VALUES ('PROD-XYZ-99', 150.5, Now());");
                currentDb.Execute("INSERT INTO ElementyLogistyczne (KodProduktu, Ilosc, DataModyfikacji) VALUES ('PROD-ABC-11', 80.0, Now());");

                TestTableDefsAndFields(currentDb);
                TestRecordsetNavigationAndRead(currentDb);
                TestDaoNullValue(currentDb);

                // ACCESS TEST 4: Parameterized QueryDef, Recordset CRUD & Domain Aggregates
                TestParameterizedQueryDefAndCrud(app, currentDb);

                // ACCESS TEST 5: GetRows (2D SAFEARRAY), FindFirst, Bookmark (VT_UI1 SAFEARRAY), Edit, DoCmd.RunSQL, Rollback & 1000-row Tracker Checkpoint Stress
                TestAdvancedAccessFeatures(app, currentDb);

                app.CloseCurrentDatabase();
                databaseOpen = false;
            }
            finally {
                if (databaseOpen) {
                    app.CloseCurrentDatabase();
                }
                currentDb?.Dispose();
                Console.Write("Quit... ");
                TestLog.Measure("Application.Quit", () => app.Quit(AcQuitOption.acQuitSaveNone));

                if (File.Exists(tempDbPath))
                    File.Delete(tempDbPath);
                string lockFile = tempDbPath.Replace(".accdb", ".laccdb");
                if (File.Exists(lockFile))
                    File.Delete(lockFile);
            }
        }

        private static void TestTableDefsAndFields(DAO.Database currentDb) {
            bool tableFound = false;
            using var tableDefs = currentDb.TableDefs;
            foreach (var td in tableDefs) {
                try {
                    string name = Convert.ToString(td.Name) ?? string.Empty;
                    if (name.Equals("ElementyLogistyczne", StringComparison.OrdinalIgnoreCase)) {
                        tableFound = true;
                        using var fields = td.Fields;
                        if (fields.Count < 4) {
                            throw new Exception($"Expected at least 4 fields in the Access table, found {fields.Count}.");
                        }
                        break;
                    }
                }
                finally {
                    td.Dispose();
                }
            }

            if (!tableFound) {
                throw new Exception("Table 'ElementyLogistyczne' was not found in the TableDefs collection.");
            }
        }

        private static void TestRecordsetNavigationAndRead(DAO.Database currentDb) {
            var rs = currentDb.OpenRecordset("SELECT KodProduktu, Ilosc FROM ElementyLogistyczne ORDER BY ID ASC");
            try {
                using var fields = rs.Fields;
                int recordCount = 0;
                double sumAmount = 0.0;

                while (!rs.EOF) {
                    recordCount++;
                    using var codeField = fields["KodProduktu"];
                    using var amountField = fields["Ilosc"];
                    string code = Convert.ToString(codeField.Value) ?? string.Empty;
                    double amount = Convert.ToDouble(amountField.Value);
                    if (string.IsNullOrEmpty(code))
                        throw new Exception("The DAO Recordset returned an empty product code.");
                    sumAmount += amount;
                    rs.MoveNext();
                }

                if (recordCount != 2 || Math.Abs(sumAmount - 230.5) > 0.01) {
                    throw new Exception($"Unexpected DAO Recordset results. Records: {recordCount}, total: {sumAmount}.");
                }
            }
            finally {
                rs.Close();
                rs.Dispose();
            }
        }

        private static void TestDaoNullValue(DAO.Database currentDb) {
            currentDb.Execute("INSERT INTO ElementyLogistyczne (KodProduktu, Ilosc, DataModyfikacji) VALUES ('PROD-NULL-00', NULL, NULL);");
            var rs = currentDb.OpenRecordset("SELECT Ilosc, DataModyfikacji FROM ElementyLogistyczne WHERE KodProduktu='PROD-NULL-00'");
            try {
                if (rs.EOF)
                    throw new Exception("The test record containing NULL was not found.");
                using var fields = rs.Fields;
                using var amount = fields["Ilosc"];
                using var modified = fields["DataModyfikacji"];

                object amountValue = amount.Value;
                object modifiedValue = modified.Value;
                if (amountValue is not ComProxy amountEmpty || !amountEmpty.IsMissing || amountEmpty != null ||
                    modifiedValue is not ComProxy modifiedEmpty || !modifiedEmpty.IsMissing || modifiedEmpty != null) {
                    throw new Exception("DAO VT_NULL did not map to an empty ComProxy as required.");
                }
            }
            finally {
                rs.Close();
                rs.Dispose();
            }
        }

        private static void TestParameterizedQueryDefAndCrud(Application app, DAO.Database currentDb) {
            // Parameterized QueryDef
            using var qd = currentDb.CreateQueryDef(
                "ZapytanieWgKodu",
                "PARAMETERS pKod TEXT(50); SELECT KodProduktu, Ilosc FROM ElementyLogistyczne WHERE KodProduktu = [pKod];"
            );
            using var prms = qd.Parameters;
            using var pKod = prms["pKod"];
            pKod.Value = "PROD-XYZ-99";

            var qRs = qd.OpenRecordset();
            try {
                if (qRs.EOF) {
                    throw new Exception("Parameterized QueryDef returned no records for PROD-XYZ-99.");
                }
                using var qFields = qRs.Fields;
                using var qAmount = qFields["Ilosc"];
                if (Math.Abs(Convert.ToDouble(qAmount.Value) - 150.5) > 0.01) {
                    throw new Exception("Parameterized QueryDef returned unexpected Ilosc value.");
                }
            }
            finally {
                qRs.Close();
                qRs.Dispose();
            }

            // Recordset AddNew / Update
            var crudRs = currentDb.OpenRecordset("ElementyLogistyczne");
            try {
                crudRs.AddNew();
                using (var f = crudRs.Fields) {
                    using var fKod = f["KodProduktu"];
                    using var fIlosc = f["Ilosc"];
                    fKod.Value = "PROD-CRUD-77";
                    fIlosc.Value = 42.25;
                }
                crudRs.Update();
            }
            finally {
                crudRs.Close();
                crudRs.Dispose();
            }

            int totalRows = (int)app.DCount("*", "ElementyLogistyczne");
            if (totalRows != 4) {
                throw new Exception($"Expected 4 rows via Access.DCount after AddNew, found {totalRows}.");
            }
        }

        private static void TestAdvancedAccessFeatures(Application app, DAO.Database currentDb) {
            // 1. GetRows -> 2D SAFEARRAY(VT_VARIANT) + FindFirst + Bookmark (SAFEARRAY(VT_UI1))
            var rs = currentDb.OpenRecordset("SELECT KodProduktu, Ilosc FROM ElementyLogistyczne ORDER BY ID ASC");
            try {
                object[,] rows = (object[,])rs.GetRows(2);
                if (rows.GetLength(1) != 2) {
                    throw new Exception("DAO Recordset.GetRows(2) did not return 2 rows.");
                }

                rs.MoveFirst();
                rs.FindFirst("KodProduktu = 'PROD-XYZ-99'");
                if (rs.NoMatch) {
                    throw new Exception("DAO Recordset.FindFirst failed to match PROD-XYZ-99.");
                }

                var bookmark = rs.Bookmark;
                rs.MoveLast();
                rs.Bookmark = bookmark;

                using var f = rs.Fields;
                using var fKod = f["KodProduktu"];
                if (Convert.ToString(fKod.Value) != "PROD-XYZ-99") {
                    throw new Exception("DAO Recordset.Bookmark (VT_UI1 SAFEARRAY) restore failed.");
                }

                // Edit & Update
                rs.Edit();
                using var fIlosc = f["Ilosc"];
                fIlosc.Value = 200.0;
                rs.Update();
            }
            finally {
                rs.Close();
                rs.Dispose();
            }

            // 2. DoCmd.RunSQL + Transaction Rollback
            app.DoCmd.RunSQL("UPDATE ElementyLogistyczne SET Ilosc = Ilosc + 1 WHERE KodProduktu = 'PROD-XYZ-99'");
            int countBefore = (int)app.DCount("*", "ElementyLogistyczne");

            using var ws = app.DBEngine.Workspaces[0];
            ws.BeginTrans();
            currentDb.Execute("INSERT INTO ElementyLogistyczne (KodProduktu, Ilosc) VALUES ('PROD-ROLLBACK', 1.0);");
            ws.Rollback();

            int countAfter = (int)app.DCount("*", "ElementyLogistyczne");
            if (countBefore != countAfter) {
                throw new Exception("DAO Workspace Rollback did not revert inserted row.");
            }

            // 3. Stress test: 1000-row DAO transaction with Tracker checkpoints
            var tracker = app.ComBehavior!.Tracker;
            ws.BeginTrans();
            var bulkRs = currentDb.OpenRecordset("ElementyLogistyczne");
            try {
                for (int i = 0; i < 1000; i++) {
                    int cp = tracker.GetCheckPoint();
                    bulkRs.AddNew();
                    bulkRs.Fields["KodProduktu"].Value = $"STRESS-{i:D4}";
                    bulkRs.Fields["Ilosc"].Value = i * 0.5;
                    bulkRs.Update();
                    tracker.MoveCheckPoint(cp);
                }
                ws.CommitTrans();
            }
            finally {
                bulkRs.Close();
                bulkRs.Dispose();
            }

            if ((int)app.DCount("*", "ElementyLogistyczne", "KodProduktu LIKE 'STRESS-*'") != 1000) {
                throw new Exception("Access 1000-row Tracker checkpoint stress test failed.");
            }
        }
    }
}
