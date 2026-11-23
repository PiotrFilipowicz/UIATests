using MSOfficeAdapter;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using UiaAdapter.ComRuntime;

public static class Program {

    private static readonly Dictionary<string, bool> TestResults = new Dictionary<string, bool>();

    [STAThread]
    public static void Main(string[] args) {
        Console.ResetColor();
        Console.WriteLine($"Diagnostic log: {OfficeTestLog.Initialize()}");
        try {
            ValidateEmptyObjectContract();
            ValidateNativeVariantContract();

            Console.WriteLine("=========================================================");
            Console.WriteLine(" STARTING EXTENDED INTEGRATION TESTS (.NET 10) ");
            Console.WriteLine("=========================================================\n");
            Console.WriteLine("\n--- It's better to switch Outlook on before ---\n");

            // Test 1: Early invoking with late invoking fallback
            Console.WriteLine("\n--- ENGINES START: Mixed (Early Invoking + Late Invoking Fallback) ---");
            TestRunner(true);

            // Test 2: Full late invoking
            Console.WriteLine("\n--- ENGINES START: FullLateInvoking ---");
            TestRunner(false);

            PrintSummaryReport();
        }
        finally { OfficeTestLog.Close(); }
    }

    public static void TestRunner(bool isStatic) {
        string suffix = isStatic ? " [Static]" : " [LateInvoke]";

        ExecuteTest($"MS Word{suffix}", () => MSOfficeAdapter.Word.WordTests.RunAll(isStatic), $"MS Word{suffix}");
        ExecuteTest($"MS PowerPoint{suffix}", () => MSOfficeAdapter.PowerPoint.PowerPointTests.RunAll(isStatic), $"MS PowerPoint{suffix}"); // Leaves Excel open.
        ExecuteTest($"MS Access{suffix}", () => MSOfficeAdapter.Access.AccessTests.RunAll(isStatic), $"MS Access{suffix}");
        ExecuteTest($"MS Excel{suffix}", () => MSOfficeAdapter.Excel.ExcelTests.RunAll(isStatic), $"MS Excel{suffix}");
        ExecuteTest($"MS Outlook{suffix}", () => MSOfficeAdapter.Outlook.OutlookTests.RunAll(isStatic), $"MS Outlook{suffix}");
    }

    private static void ValidateEmptyObjectContract() {
        var empty = ComProxy.Missing();
        if (!empty.IsMissing || !(empty == null) || empty != null) {
            throw new InvalidOperationException("The empty ComProxy contract (IsMissing/==null/!=null) was violated.");
        }
    }

    private static unsafe void ValidateNativeVariantContract() {
        AssertVariantRoundTrip("BSTR", "A\0B — ąęść");
        AssertVariantRoundTrip("Int16", (short)-12345);
        AssertVariantRoundTrip("UInt16", (ushort)54321);
        AssertVariantRoundTrip("Int32", -123456789);
        AssertVariantRoundTrip("UInt32", 4_000_000_000u);
        AssertVariantRoundTrip("Int64", -5_000_000_000L);
        AssertVariantRoundTrip("UInt64", 10_000_000_000UL);
        AssertVariantRoundTrip("SByte", (sbyte)-100);
        AssertVariantRoundTrip("Byte", (byte)250);
        AssertVariantRoundTrip("Boolean", true);
        AssertVariantRoundTrip("Single", 123.25f);
        AssertVariantRoundTrip("Double", 12345.6789d);
        AssertVariantRoundTrip("Decimal", 98765.4321m);
        AssertVariantRoundTrip("DateTime", new DateTime(2026, 11, 6, 12, 34, 56, DateTimeKind.Unspecified));

        int emptyVariantSize = IntPtr.Size == 8 ? 24 : 16;
        byte* emptyVariant = stackalloc byte[emptyVariantSize];
        ComStubOps.VariantInit((IntPtr)emptyVariant);
        try {
            object emptyResult = ComStubOps.VariantToObject<ComProxy>(emptyVariant);
            if (emptyResult is not ComProxy empty || !empty.IsMissing || empty != null) {
                throw new InvalidOperationException("VT_EMPTY did not map to an empty ComProxy.");
            }
        }
        finally {
            ComStubOps.VariantClear((IntPtr)emptyVariant);
        }

        object stringResult = RoundTripVariant(new[] { "Step_Node_0", "Zażółć", "A\0B", string.Empty });
        if (stringResult is not string[] strings ||
            !strings.SequenceEqual(new[] { "Step_Node_0", "Zażółć", "A\0B", string.Empty })) {
            throw new InvalidOperationException("The SAFEARRAY(VT_BSTR) round trip failed.");
        }

        object intResult = RoundTripVariant(new[] { int.MinValue, -1, 0, int.MaxValue });
        if (intResult is not int[] integers ||
            !integers.SequenceEqual(new[] { int.MinValue, -1, 0, int.MaxValue })) {
            throw new InvalidOperationException("The SAFEARRAY(VT_I4) round trip failed.");
        }

        object mixedResult = RoundTripVariant(new object[] { "Alpha", 42, true, 12.5d });
        if (mixedResult is not object[] mixed || mixed.Length != 4 ||
            Convert.ToString(mixed[0]) != "Alpha" || Convert.ToInt32(mixed[1]) != 42 ||
            !Convert.ToBoolean(mixed[2]) || Math.Abs(Convert.ToDouble(mixed[3]) - 12.5d) > 0.0001d) {
            throw new InvalidOperationException("The SAFEARRAY(VT_VARIANT) round trip failed.");
        }

        object[,] matrix = {
            { "A1", 10 },
            { "A2", 20.5d }
        };
        object matrixResult = RoundTripVariant(matrix);
        if (matrixResult is not object[,] output || output.GetLength(0) != 2 || output.GetLength(1) != 2 ||
            Convert.ToString(output[0, 0]) != "A1" || Convert.ToInt32(output[0, 1]) != 10 ||
            Convert.ToString(output[1, 0]) != "A2" || Math.Abs(Convert.ToDouble(output[1, 1]) - 20.5d) > 0.0001d) {
            throw new InvalidOperationException("The two-dimensional SAFEARRAY(VT_VARIANT) round trip failed.");
        }
    }

    private static unsafe object RoundTripVariant(object value) {
        int variantSize = IntPtr.Size == 8 ? 24 : 16;
        byte* variant = stackalloc byte[variantSize];
        ComStubOps.VariantInit((IntPtr)variant);
        try {
            ComStubOps.ObjectToVariant(value, variant);
            return ComStubOps.VariantToObject<ComProxy>(variant);
        }
        finally {
            ComStubOps.VariantClear((IntPtr)variant);
        }
    }

    private static void AssertVariantRoundTrip<T>(string name, T expected) where T : IEquatable<T> {
        object actual = RoundTripVariant(expected!);
        if (actual is not T typed || !expected.Equals(typed)) {
            throw new InvalidOperationException($"VARIANT round trip failed for {name}. Expected '{expected}', got '{actual}'.");
        }
    }

    private static void ExecuteTest(string appName, Action testAction, string reportKey) {
        OfficeTestLog.SetScenario(reportKey);
        Console.ForegroundColor = ConsoleColor.Cyan;
        Console.Write($"[TEST] Running {appName}... ");
        Console.ResetColor();

        try {
            OfficeTestLog.Measure("Scenario", testAction);
            Console.ForegroundColor = ConsoleColor.Green;
            Console.WriteLine("PASSED");
            TestResults[reportKey] = true;
        }
        catch (Exception ex) {
            Console.ForegroundColor = ConsoleColor.Red;
            Console.WriteLine("FAILED");
            Console.WriteLine($" Error: {ex.Message}");
            if (ex.InnerException != null) {
                Console.WriteLine($" Inner exception: {ex.InnerException.Message}");
            }
            TestResults[reportKey] = false;
        }
        finally {
            Console.ResetColor();
        }
    }

    private static void PrintSummaryReport() {
        Console.WriteLine("\n=========================================================");
        Console.WriteLine(" TEST SUMMARY ");
        Console.WriteLine("=========================================================");

        bool allPassed = true;
        foreach (var result in TestResults) {
            Console.Write($" {result.Key,-35} : ");
            if (result.Value) {
                Console.ForegroundColor = ConsoleColor.Green;
                Console.WriteLine("PASSED");
            }
            else {
                Console.ForegroundColor = ConsoleColor.Red;
                Console.WriteLine("FAILED");
                allPassed = false;
            }
            Console.ResetColor();
        }

        Console.WriteLine("=========================================================");
        if (allPassed) {
            Console.ForegroundColor = ConsoleColor.Green;
            Console.WriteLine(" ALL TESTS PASSED :) ");
        }
        else {
            Console.ForegroundColor = ConsoleColor.Red;
            Console.WriteLine(" ONE OR MORE TEST SCENARIOS FAILED ");
            Environment.ExitCode = 1;
        }
        Console.ResetColor();
        Console.WriteLine("=========================================================");
    }
}

// =========================================================================
// 1. ADVANCED MS WORD TESTS
// =========================================================================
namespace MSOfficeAdapter.Word {
    public static class WordTests {
        public static void RunAll(bool isStatic) {
            var app = OfficeTestLog.Measure("Application.Create (Word.Application)",
                () => Application.Create("Word.Application"));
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

                // WORD TEST 1: Iterate over table rows and cells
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

                // WORD TEST 2: Bookmarks and Find & Replace
                TestBookmarksAndFindReplace(doc);

                // WORD TEST 3: Iterate over paragraphs and work with subranges
                TestParagraphsAndSubRanges(doc);

                // 5. Document statistics (word and character counts)
                if (doc.Words.Count < 5) {
                    throw new Exception($"Expected at least 5 words in the document, found {doc.Words.Count}.");
                }

                // 6. Verify the active document, save it, and close it
                if (app.Documents.Count > 0) {
                    Document active = app.ActiveDocument;
                    if (active.Tables.Count != 1)
                        throw new Exception("The active document does not contain exactly one table.");
                }

                doc.SaveAs2(FileName: tempFile);
                OfficeTestLog.Measure("Document.Close", () => doc.Close(WdSaveOptions.wdDoNotSaveChanges));
            }
            finally {
                Console.Write("Quit... ");
                OfficeTestLog.Measure("Application.Quit", () => app.Quit(WdSaveOptions.wdDoNotSaveChanges));
                OfficeTestLog.Measure("Application.Dispose", () => app.Dispose());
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

            // Create and verify the bookmark
            Bookmark bm = doc.Bookmarks.Add("UiaTestBookmark", p.Range);
            if (doc.Bookmarks.Count == 0 || !doc.Bookmarks.Exists("UiaTestBookmark")) {
                throw new Exception("Failed to create or verify the bookmark.");
            }

            // Test Find & Replace within the range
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

            // Test extracting a substring with a subrange
            Range subRange = doc.Range(newP.Range.Start, newP.Range.Start + 6);
            if (subRange.Text != "Sample") {
                throw new Exception($"The subrange did not match. Got '{subRange.Text}'.");
            }
        }
    }
}

//=========================================================================
// 2. ADVANCED MS EXCEL TESTS
//=========================================================================
namespace MSOfficeAdapter.Excel {
    public static class ExcelTests {
        public static void RunAll(bool isStatic) {
            var app = OfficeTestLog.Measure("Application.Create (Excel.Application)",
                () => Application.Create("Excel.Application"));
            Console.Write("Started... ");
            app.ComBehavior?.InvokeType = isStatic ? InvokeMode.Static : InvokeMode.Late;

            app.Visible = false; // it is necessary to set Visible = false to make excel closing when Quit() is called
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

                    // Build a formula for each row (sum of Q1 and Q2)
                    ws.Cells[excelRow, 4].Formula = $"=SUM(B{excelRow}:C{excelRow})";
                }

                // 3. Grand total row
                int totalRow = 5;
                ws.Cells[totalRow, 1].Value = "TOTAL";
                ws.Cells[totalRow, 2].Formula = "=SUM(B2:B4)";
                ws.Cells[totalRow, 3].Formula = "=SUM(C2:C4)";
                ws.Cells[totalRow, 4].Formula = "=SUM(D2:D4)";

                // Recalculate formulas and verify the resulting cell value
                ws.Calculate();
                double totalRevenue = Convert.ToDouble(ws.Cells[totalRow, 4].Value);
                double expectedTotal = 12000.50 + 15000.75 + 8500.00 + 7200.00 + 4300.20 + 5100.40;
                if (Math.Abs(totalRevenue - expectedTotal) > 0.01) {
                    throw new Exception($"Excel calculation failed. Expected {expectedTotal}, got {totalRevenue}.");
                }

                // 4. Advanced range formatting (colors, bold text, and column widths)
                Range headerRange = ws.Range("A1", "D1");
                headerRange.Font.Bold = true;
                headerRange.Interior.Color = 0x4F81BD;
                headerRange.Font.Color = 0xFFFFFF;

                Range totalRange = ws.Range($"A{totalRow}", $"D{totalRow}");
                totalRange.Font.Bold = true;
                totalRange.Borders[XlBordersIndex.xlEdgeTop].LineStyle = XlLineStyle.xlContinuous;
                totalRange.Borders[XlBordersIndex.xlEdgeBottom].LineStyle = XlLineStyle.xlDouble;
                ws.Columns["A:D"].AutoFit();

                // EXCEL TEST 1: Bulk read/write of a 2D array and two-argument .Item(r, c) indexing
                TestBulkMatrixAndDualIndexers(app, ws);

                // 5. Add a second worksheet and test the collection
                Worksheet wsLogs = (Worksheet)wb.Worksheets.Add(Before: ws);
                wsLogs.Name = "Audit Trail";
                wsLogs.Cells[1, 1].Value = "Event Timestamp";
                wsLogs.Cells[1, 2].Value = "Status Description";
                wsLogs.Cells[2, 1].Value = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                wsLogs.Cells[2, 2].Value = "The system test passed.";

                // EXCEL TEST 2: Worksheet lookup by name and index, enumeration, and page setup
                TestWorksheetsCollectionAndPageSetup(wb, wsLogs);

                // Save the workbook and release resources
                wb.SaveAs(Filename: tempFile);
                wb.Close(SaveChanges: false);
            }
            finally {
                Console.Write("Quit... ");
                OfficeTestLog.Measure("Application.Quit", () => app.Quit());
                OfficeTestLog.Measure("Application.Dispose", () => app.Dispose());
                if (File.Exists(tempFile))
                    File.Delete(tempFile);
            }
        }

        private static void TestBulkMatrixAndDualIndexers(Application app, Worksheet ws) {
            // Write a 2D array to the range in one operation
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

            // Test the explicit two-argument Range.Item(row, col) indexer
            object cellVal1 = targetRange.Item(1, 1).Value;
            object cellVal2 = targetRange.Item(2, 2).Value;

            if (Convert.ToString(cellVal1) != "M1" || Convert.ToInt32(cellVal2) != 200) {
                throw new Exception("Failed to read through Excel's two-argument .Item(row, col) indexer.");
            }

            // Test the NumberFormat property
            Range numRange = ws.Range("B10", "B11");
            string thousandSep = app.ThousandsSeparator; // w PL: " " (twarda spacja lub zwykła)
            string decimalSep = app.DecimalSeparator;    // w PL: ","

            // trzeba koniecznie ustawić en-US (LCID = 1033) w funkcji Invoke, ponieważ taki jest standard. Na razie jest ustawienie lokalne LCID=0
            // Zbuduj ciąg zgodny z lokalnym Excelem
            // Wywołaj metodę z .tlb dla formatu lokalnego
            numRange.NumberFormat = $"#{thousandSep}##0{decimalSep}00 \"PLN\"";
        }

        private static void TestWorksheetsCollectionAndPageSetup(Workbook wb, Worksheet wsLogs) {
            if (wb.Worksheets.Count < 2) {
                throw new Exception("The Worksheets collection contains fewer than two worksheets.");
            }

            // Access a worksheet by name and by its one-based index
            Worksheet sheetByName = wb.Worksheets["Audit Trail"];
            Worksheet sheetByIndex = wb.Worksheets[1];

            if (sheetByName.Name != wsLogs.Name) {
                throw new Exception("Worksheet lookup by name failed.");
            }

            // Enumerate Worksheets using native foreach
            int sheetCount = 0;
            foreach (Worksheet sheet in wb.Worksheets) {
                if (!string.IsNullOrEmpty(sheet.Name)) {
                    sheetCount++;
                }
            }

            if (sheetCount != wb.Worksheets.Count) {
                throw new Exception("The number of worksheets enumerated does not match Worksheets.Count.");
            }

            // Test the PageSetup property
            wsLogs.PageSetup.Orientation = XlPageOrientation.xlLandscape;
        }
    }
}

// =========================================================================
// 3. ADVANCED MS POWERPOINT TESTS
// =========================================================================
namespace MSOfficeAdapter.PowerPoint {
    public static class PowerPointTests {
        public static void RunAll(bool isStatic) {

            var app = OfficeTestLog.Measure("Application.Create (PowerPoint.Application)",
                () => Application.Create("PowerPoint.Application"));
            Console.Write("Started... ");
            app.ComBehavior?.InvokeType = isStatic ? InvokeMode.Static : InvokeMode.Late;

            app.Visible = Office.MsoTriState.msoTrue;
            app.WindowState = PpWindowState.ppWindowMinimized;

            string tempFile = Path.Combine(Path.GetTempPath(), $"UiaTest_PPT_{Guid.NewGuid():N}.pptx");

            try {
                Presentation pres = app.Presentations.Add(Office.MsoTriState.msoTrue);

                // -----------------------------------------------------------------
                // SLIDE 1: Title and presentation metadata
                // -----------------------------------------------------------------
                Slide slide1 = pres.Slides.Add(1, PpSlideLayout.ppLayoutTitle);
                slide1.Shapes[1].TextFrame.TextRange.Text = "UiaAdapter System Architecture";
                slide1.Shapes[1].TextFrame.TextRange.Text = "UiaAdapter System Architecture";
                slide1.Shapes[2].TextFrame.TextRange.Text = "Advanced Visual Verification of COM Structures and the .NET 10 Engine";

                // -----------------------------------------------------------------
                // SLIDE 2: Complex geometry, colors, and shape grouping
                // -----------------------------------------------------------------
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

                // POWERPOINT TEST 1: Enumerate Shapes and inspect their geometry
                TestShapeIterationAndProperties(slide2);

                // -----------------------------------------------------------------
                // SLIDE 3: Dynamic TextRange formatting and logging
                // -----------------------------------------------------------------
                Slide slide3 = pres.Slides.Add(3, PpSlideLayout.ppLayoutBlank);
                Office.MsoTextOrientation orientation = Office.MsoTextOrientation.msoTextOrientationHorizontal;

                Shape logContainer = slide3.Shapes.AddTextbox(orientation, Left: 40, Top: 30, Width: 640, Height: 440);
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
                tr.InsertAfter("• [INTEROP] Detected native mapping of floating-point structures.\n");
                tr.InsertAfter("• [GRAPHICS] 2D vector transformation engine validation complete.\n");

                tr.Lines(1, 1).Font.Bold = Office.MsoTriState.msoTrue;
                tr.Lines(1, 1).Font.Size = 16;
                tr.Lines(1, 1).Font.Color.RGB = 0xC0392B;

                TextRange foundRange = tr.Find(FindWhat: "SUCCESS");
                while (foundRange != null) {
                    foundRange.Font.Bold = Office.MsoTriState.msoTrue;
                    foundRange.Font.Color.RGB = 0x27AE60;
                    foundRange = tr.Find(FindWhat: "SUCCESS", After: foundRange.Start + foundRange.Length);
                }

                // -----------------------------------------------------------------
                // SLIDE 4: Table object integration
                // -----------------------------------------------------------------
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

                pptTable.Cell(3, 1).Shape.TextFrame.TextRange.Text = "COM Version Compatibility";
                pptTable.Cell(3, 2).Shape.TextFrame.TextRange.Text = "Version-Dependent (Strict)";
                pptTable.Cell(3, 3).Shape.TextFrame.TextRange.Text = "Version-Independent (Polymorphic)";

                pptTable.Cell(4, 1).Shape.TextFrame.TextRange.Text = "Type Safety";
                pptTable.Cell(4, 2).Shape.TextFrame.TextRange.Text = "Compile Time (Type-Safe)";
                pptTable.Cell(4, 3).Shape.TextFrame.TextRange.Text = "Runtime (Duck-Typing)";

                // -----------------------------------------------------------------
                // SLIDE 5: Dynamic charts (Chart object)
                // -----------------------------------------------------------------
                Slide slide5 = pres.Slides.Add(5, PpSlideLayout.ppLayoutBlank);
                Shape chartShape = slide5.Shapes.AddChart(Office.XlChartType.xlColumnClustered, Left: 70, Top: 60, Width: 580, Height: 350);
                Chart pptChart = chartShape.Chart;
                var chartData = pptChart.ChartData;

                var excelWorkbook = chartData.Workbook.As<Excel.Workbook>();
                var excelApplication =excelWorkbook.Application;
                excelWorkbook.Close(SaveChanges: false);
                // It will not close the last instance of Excel.Application,
                // even if it was created by the PowerPoint.ChartData.Workbook property.
                excelApplication.Quit();

                if (pptChart.HasTitle) {
                    pptChart.ChartTitle.Text = "Proxy Performance Overhead Ratio [Lower Is Better]";
                }

                SeriesCollection seriesColl = pptChart.SeriesCollection();
                if (seriesColl.Count > 0) {
                    Series series1 = seriesColl.Item(1);
                    series1.Name = "CPU Overhead (%)";
                    series1.Format.Fill.ForeColor.RGB = 0xE67E22;
                }

                // POWERPOINT TEST 2: Change the background, set a slide transition, and duplicate the slide
                TestSlideTransitionsAndDuplication(pres, slide5);

                if (pres.Slides.Count < 5) {
                    throw new Exception($"Expected at least 5 PowerPoint slides, found {pres.Slides.Count}.");
                }

                pres.Slides[2].Layout = PpSlideLayout.ppLayoutObject;
                var invokeType = app.ComBehavior!.InvokeType;
                pres.SaveAs(FileName: tempFile, FileFormat: PpSaveAsFileType.ppSaveAsDefault);
                pres.Close();

                if (File.Exists(tempFile))
                    File.Delete(tempFile);
            }
            finally {

                Console.Write("Quit... ");
                OfficeTestLog.Measure("Application.Quit", () => app.Quit());
                OfficeTestLog.Measure("Application.Dispose", () => app.Dispose());
                if (File.Exists(tempFile))
                    File.Delete(tempFile);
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

        private static void TestSlideTransitionsAndDuplication(Presentation pres, Slide slide) {
            // Background color and transition effect
            slide.Background.Fill.Solid();
            slide.Background.Fill.ForeColor.RGB = 0xECF0F1;
            slide.SlideShowTransition.EntryEffect = PpEntryEffect.ppEffectFade;

            // Duplicate the slide and move the copy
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
namespace MSOfficeAdapter.Outlook {
    public static class OutlookTests {
        public static void RunAll(bool isStatic) {
            var app = OfficeTestLog.Measure("Application.Create (Outlook.Application)",
                () => Application.Create("Outlook.Application"));
            app.ComBehavior?.InvokeType = isStatic ? InvokeMode.Static : InvokeMode.Late;

            Console.Write("Started... ");
            try {
                NameSpace ns = OfficeTestLog.Measure("Application.GetNamespace (MAPI)",
                    () => app.GetNamespace("MAPI"));
                OfficeTestLog.Measure("NameSpace.Logon", () => ns.Logon(Profile: "Outlook", Password: "", ShowDialog: false, NewSession: true));

                // 1. Create a high-priority draft email
                MailItem mail = (MailItem)app.CreateItem(OlItemType.olMailItem);
                mail.Subject = "[URGENT] Integration-Core Test Environment Health Report";
                mail.To = "dev-ops@example.com; QA-team@example.com";
                mail.CC = "manager@example.com";
                mail.Importance = OlImportance.olImportanceHigh;

                mail.HTMLBody = @"
<h2>Pipeline Integration Status</h2>
<p>All COM interop subsystems were successfully mapped to native runtime types.</p>
";

                if (mail.CC != "manager@example.com") {
                    throw new System.Exception("The CC field did not retain the expected recipient.");
                }

                // OUTLOOK TEST 1: Add a recipient and enumerate the Recipients collection
                TestMailRecipients(mail);

                // 2. Create a contact (ContactItem)
                ContactItem contact = (ContactItem)app.CreateItem(OlItemType.olContactItem);
                contact.FirstName = "Jan";
                contact.LastName = "Kowalski";
                contact.Email1Address = "j.kowalski@firma.pl";
                contact.CompanyName = "UiaAdapter Industries Inc.";
                contact.JobTitle = "Principal Core Architect";

                if (contact.FullName != "Jan Kowalski") {
                    throw new System.Exception("ContactItem.FullName did not match the expected name.");
                }

                // OUTLOOK TEST 2: Create and verify AppointmentItem and TaskItem objects
                TestAppointmentAndTaskItems(app);

                mail.Close(OlInspectorClose.olDiscard);
                contact.Close(OlInspectorClose.olDiscard);
            }
            finally {
                //We do not want to Close the Outlook application, as it may be running in the background for other purposes. Instead, we will just dispose of the application object.
                Console.Write("Dispose... ");
                OfficeTestLog.Measure("Application.Dispose", () => app.Dispose());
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

        private static void TestAppointmentAndTaskItems(Application app) {
            // Create a calendar appointment
            AppointmentItem appt = (AppointmentItem)app.CreateItem(OlItemType.olAppointmentItem);
            appt.Subject = "UiaAdapter .NET 10 Architecture Review";
            appt.Start = DateTime.Now.AddDays(1);
            appt.End = DateTime.Now.AddDays(1).AddHours(1);
            appt.Location = "Microsoft Teams / Conference Room";
            appt.ReminderSet = true;
            appt.ReminderMinutesBeforeStart = 15;
            appt.BusyStatus = OlBusyStatus.olBusy;

            if (appt.ReminderMinutesBeforeStart != 15) {
                throw new System.Exception("The appointment reminder was not set to 15 minutes before the start.");
            }
            appt.Close(OlInspectorClose.olDiscard);
            appt.Dispose();

            // Create a task
            TaskItem task = (TaskItem)app.CreateItem(OlItemType.olTaskItem);
            task.Subject = "Verify Native AOT Allocations in the Generator";
            task.StartDate = DateTime.Now;
            task.DueDate = DateTime.Now.AddDays(3);
            task.Status = OlTaskStatus.olTaskInProgress;
            task.PercentComplete = 50;

            if (task.PercentComplete != 50) {
                throw new System.Exception("TaskItem.PercentComplete did not retain the expected value of 50.");
            }
            task.Close(OlInspectorClose.olDiscard);
            task.Dispose();
        }
    }
}

// =========================================================================
// 5. ADVANCED MS ACCESS TESTS
// =========================================================================
namespace MSOfficeAdapter.Access {
    public static class AccessTests {
        public static void RunAll(bool isStatic) {
            var app = OfficeTestLog.Measure("Application.Create (Access.Application)",
                () => Application.Create("Access.Application"));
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

                // 1. Initialize the ACCDB database file
                app.NewCurrentDatabase(tempDbPath, AcNewDatabaseFormat.acNewDatabaseFormatAccess2007);
                databaseOpen = true;

                currentDb = app.CurrentDb();
                if (currentDb == null) {
                    throw new Exception("The database engine did not initialize the working database file.");
                }

                // 2. Run DDL (CREATE TABLE)
                string createTableSql = @"
                CREATE TABLE ElementyLogistyczne (
                    ID COUNTER PRIMARY KEY,
                    KodProduktu TEXT(50) NOT NULL,
                    Ilosc DOUBLE,
                    DataModyfikacji DATETIME
                );";
                currentDb.Execute(createTableSql);

                // 3. Run DML (INSERT)
                string insertSql1 = "INSERT INTO ElementyLogistyczne (KodProduktu, Ilosc, DataModyfikacji) VALUES ('PROD-XYZ-99', 150.5, Now());";
                string insertSql2 = "INSERT INTO ElementyLogistyczne (KodProduktu, Ilosc, DataModyfikacji) VALUES ('PROD-ABC-11', 80.0, Now());";
                currentDb.Execute(insertSql1);
                currentDb.Execute(insertSql2);

                // ACCESS TEST 1: Inspect table and column metadata (TableDefs and Fields)
                TestTableDefsAndFields(currentDb);

                // ACCESS TEST 2: Read and navigate a DAO Recordset
                TestRecordsetNavigationAndRead(currentDb);

                // ACCESS TEST 3: VT_NULL returned from a DAO field must not become CLR null.
                TestDaoNullValue(currentDb);

                app.CloseCurrentDatabase();
                databaseOpen = false;
            }
            finally {
                if (databaseOpen) {
                    app.CloseCurrentDatabase();
                }
                currentDb?.Dispose();
                Console.Write("Quit... ");
                OfficeTestLog.Measure("Application.Quit", () => app.Quit(AcQuitOption.acQuitSaveNone));
                OfficeTestLog.Measure("Application.Dispose", () => app.Dispose());

                if (File.Exists(tempDbPath)) {
                    File.Delete(tempDbPath);
                }

                string lockFile = tempDbPath.Replace(".accdb", ".laccdb");
                if (File.Exists(lockFile)) {
                    File.Delete(lockFile);
                }
            }
        }

        private static void TestTableDefsAndFields(DAO.Database currentDb) {
            bool tableFound = false;

            // Enumerate TableDefs using native foreach
            using var tableDefs = currentDb.TableDefs;
            foreach (var td in tableDefs) {
                try {
                    string name = Convert.ToString(td.Name) ?? string.Empty;
                    if (name.Equals("ElementyLogistyczne", StringComparison.OrdinalIgnoreCase)) {
                        tableFound = true;
                        using var fields = td.Fields;
                        int fieldCount = fields.Count;
                        if (fieldCount < 4) {
                            throw new Exception($"Expected at least 4 fields in the Access table, found {fieldCount}.");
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
            // Open the DAO Recordset cursor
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
    }
}
