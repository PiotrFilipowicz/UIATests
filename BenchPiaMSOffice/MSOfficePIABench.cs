using BenchmarkDotNet.Attributes;
using BenchmarkDotNet.Engines;
using BenchmarkDotNet.Running;
using Microsoft.Diagnostics.Tracing.Parsers.MicrosoftWindowsWPF;
using Microsoft.Office.Core;
//using Microsoft.Office.Interop.Outlook;
//using Microsoft.Office.Interop.Word;
using System;
using System.IO;
using System.Runtime.InteropServices;
using Access = Microsoft.Office.Interop.Access;
using Excel = Microsoft.Office.Interop.Excel;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;
using Word = Microsoft.Office.Interop.Word;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OfficeBenchmarks {
    internal static class ComHelper {
        public static void Release(object obj) {
            if (obj != null && Marshal.IsComObject(obj))
                Marshal.ReleaseComObject(obj);
        }
        public static void Release(params object[] comObjects) {
            foreach (var obj in comObjects)
                Release(obj);
        }
    }

    // ---------------------------------------------------------
    // 1. WORD PIA BENCHMARK
    // ---------------------------------------------------------
    [SimpleJob(RunStrategy.Monitoring, warmupCount: 1, iterationCount: 5)]
    [MemoryDiagnoser]
    public class WordBench {
        private string _tempPdf;

        [GlobalSetup]
        public void Setup() => _tempPdf = Path.Combine(Path.GetTempPath(), "pia_bench_word.pdf");

        [Benchmark, STAThread]
        public void Word_Create1000Paragraphs_AndExportPdf() {
            Word.Application app = null;
            Word.Documents docs = null;
            Word.Document doc = null;
            Word.Range range = null;

            try {
                app = new Word.Application { Visible = false, ScreenUpdating = false };
                docs = app.Documents;
                doc = docs.Add();
                range = doc.Content;
                Word.Bookmark bookmark = doc.Bookmarks.Add("UiaTestBookmark");

                for (int i = 0; i < 1000; i++) {
                    // 1. Wywołanie COM: ustawienie tekstu na końcu zakresu
                    range.Text = $"Benchmark paragraph line {i + 1}.";
                    // 2. Wywołanie COM: wstawienie znaku nowego akapitu (tworzy nową linijkę)
                    range.InsertParagraphAfter();
                    // 3. Wywołanie COM: przesunięcie zakresu na sam koniec dokumentu przed kolejną iteracją
                    range.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                }

                doc.ExportAsFixedFormat(_tempPdf, Word.WdExportFormat.wdExportFormatPDF);
                doc.Close(Word.WdSaveOptions.wdDoNotSaveChanges);
            }
            finally {
                ComHelper.Release(range, doc, docs);
                app?.Quit(Word.WdSaveOptions.wdDoNotSaveChanges);
                ComHelper.Release(app);
            }
        }
    }

    // ---------------------------------------------------------
    // 2. EXCEL PIA BENCHMARK (Chatty vs. Batched)
    // ---------------------------------------------------------
    [SimpleJob(RunStrategy.Monitoring, warmupCount: 1, iterationCount: 5)]
    [MemoryDiagnoser]
    public class ExcelBench {
        private const int Rows = 100;
        private const int Cols = 10;

        [Benchmark, STAThread]
        public void Excel_WriteCells_Chatty() {
            RunExcel(batched: false);
        }

        [Benchmark(Baseline = true), STAThread]
        public void Excel_WriteCells_Batched2DArray() {
            RunExcel(batched: true);
        }

        private static void RunExcel(bool batched) {
            Excel.Application app = null;
            Excel.Workbooks workbooks = null;
            Excel.Workbook wb = null;
            Excel.Worksheet ws = null;
            Excel.Range rng = null;
            dynamic activeSheet = null;
            dynamic start = null;
            dynamic end = null;


            try {
                app = new Excel.Application {
                    Visible = false,
                    ScreenUpdating = false,
                    DisplayAlerts = false
                };
                workbooks = app.Workbooks;
                wb = workbooks.Add();
                activeSheet = wb.ActiveSheet;
                ws = activeSheet;

                if (batched) {
                    var data = new object[Rows, Cols];
                    for (int r = 0; r < Rows; r++)
                        for (int c = 0; c < Cols; c++)
                            data[r, c] = r * Cols + c;

                    start = ws.Cells[1, 1];
                    end = ws.Cells[Rows, Cols];
                    rng = ws.Range[start, end];
                    rng.Value2 = data;
                }
                else {
                    for (int r = 1; r <= Rows; r++)
                        for (int c = 1; c <= Cols; c++)
                            ws.Cells[r, c].Value2 = r * Cols + c;
                }

                wb.Close(false);
            }
            finally {
                ComHelper.Release(start, end, rng, ws, activeSheet, wb, workbooks);
                app?.Quit();
                ComHelper.Release(app);
            }
        }
    }

    // ---------------------------------------------------------
    // 3. POWERPOINT PIA BENCHMARK
    // ---------------------------------------------------------
    [SimpleJob(RunStrategy.Monitoring, warmupCount: 1, iterationCount: 5)]
    [MemoryDiagnoser]
    public class PowerPointBench {
        private string _tempPdf;

        [GlobalSetup]
        public void Setup() => _tempPdf = Path.Combine(Path.GetTempPath(), "pia_bench_ppt.pdf");

        [Benchmark, STAThread]
        public void PowerPoint_Create30Slides_AndExportPdf() {
            PowerPoint.Application app = null;
            PowerPoint.Presentations presentations = null;
            PowerPoint.Presentation pres = null;
            PowerPoint.Slides slides = null;

            try {
                app = new PowerPoint.Application();
                presentations = app.Presentations;
                pres = presentations.Add(MsoTriState.msoFalse); // Headless window
                slides = pres.Slides;

                for (int i = 1; i <= 30; i++) {
                    var slide = slides.Add(i, PowerPoint.PpSlideLayout.ppLayoutTitleOnly);
                    var shapes = slide.Shapes; ComHelper.Release(slide);
                    var titleShape = shapes.Title; ComHelper.Release(shapes);
                    var textFrame = titleShape.TextFrame; ComHelper.Release(titleShape);
                    var textRange = textFrame.TextRange; ComHelper.Release(textFrame);
                    textRange.Text = $"Slide {i}";
                    ComHelper.Release(textRange);
                }

                pres.ExportAsFixedFormat(_tempPdf, PowerPoint.PpFixedFormatType.ppFixedFormatTypePDF);
                pres.Close();
            }
            finally {
                ComHelper.Release(slides, pres, presentations);
                app?.Quit();
                ComHelper.Release(app);
            }
        }
    }

    // ---------------------------------------------------------
    // 4. OUTLOOK PIA BENCHMARK (Items vs. GetTable)
    // ---------------------------------------------------------
    [SimpleJob(RunStrategy.Monitoring, warmupCount: 1, iterationCount: 5)]
    [MemoryDiagnoser]
    public class OutlookBench {
        [Benchmark, STAThread]
        public int Outlook_EnumerateInbox_ItemsLoop() {
            Outlook.Application app = null;
            Outlook.NameSpace ns = null;
            Outlook.MAPIFolder inbox = null;
            Outlook.Items items = null;

            try {
                app = new Outlook.Application();
                ns = app.GetNamespace("MAPI");
                inbox = ns.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderInbox);
                items = inbox.Items;
                foreach (var item in items) {
                    if (item is Outlook.MailItem mail)
                        _ = mail.Subject;
                    ComHelper.Release(item);
                }
                return items.Count;
            }
            finally {
                ComHelper.Release(items, inbox, ns, app);
            }
        }

        [Benchmark(Baseline = true), STAThread]
        public int Outlook_EnumerateInbox_Table() {
            Outlook.Application app = null;
            Outlook.NameSpace ns = null;
            Outlook.MAPIFolder inbox = null;
            Outlook.Table table = null;

            try {
                app = new Outlook.Application();
                ns = app.GetNamespace("MAPI");
                inbox = ns.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderInbox);
                table = inbox.GetTable();

                int count = 0;
                while (!table.EndOfTable) {
                    Outlook.    Row row = table.GetNextRow();
                    ComHelper.Release(row);
                    count++;
                }
                return count;
            }
            finally {
                ComHelper.Release(table, inbox, ns, app);
            }
        }
    }

    // ---------------------------------------------------------
    // 5. ACCESS PIA BENCHMARK (UI + DAO Transaction)
    // ---------------------------------------------------------
    [SimpleJob(RunStrategy.Monitoring, warmupCount: 1, iterationCount: 5)]
    [MemoryDiagnoser]
    public class AccessBench {
        private string _dbPath;

        [GlobalSetup]
        public void Setup() {
            Access.Application app = null;
            Access.Dao.Database db = null;
            try {
                _dbPath = Path.Combine(Path.GetTempPath(), "pia_bench.accdb");
                if (File.Exists(_dbPath))
                    File.Delete(_dbPath);

                var accessType = Type.GetTypeFromProgID("Access.Application", throwOnError: true);
                app = (Access.Application)Activator.CreateInstance(accessType);
                app.NewCurrentDatabase(_dbPath);
                db = app.CurrentDb();
                db.Execute("CREATE TABLE BenchItems (Id COUNTER PRIMARY KEY, Label TEXT(100))");
                app.CloseCurrentDatabase();
            }
            finally {
                ComHelper.Release(db);
                app?.Quit(Access.AcQuitOption.acQuitSaveNone);
                ComHelper.Release(app);
            }
        }

        [Benchmark, STAThread]
        public void Access_Insert1000Rows_DaoTransaction() {
            Access.Application app = null;
            Access.Dao.Database db = null;
            Access.Dao._DBEngine dbEngine = null;
            Access.Dao.Workspaces workspaces = null;
            Access.Dao.Workspace ws = null;
            Access.Dao.Recordset rs = null;
            Access.Dao.Fields fields = null;
            try {
                var accessType = Type.GetTypeFromProgID("Access.Application", throwOnError: true);
                app = (Access.Application)Activator.CreateInstance(accessType);
                app.OpenCurrentDatabase(_dbPath);
                db = app.CurrentDb();
                dbEngine = app.DBEngine;          // 1. osobna zmenna!
                workspaces = dbEngine.Workspaces; // 2. osobna zmenna!
                ws = workspaces[0];
                ws.BeginTrans();
                rs = db.OpenRecordset("BenchItems");

                fields = rs.Fields;
                for (int i = 0; i < 1000; i++) {
                    rs.AddNew();
                    var field = fields["Label"];
                    field.Value = $"Row {i}";
                    ComHelper.Release(field);
                    rs.Update();
                }
                rs.Close();
                ws.CommitTrans();
                app.CloseCurrentDatabase();
            }
            finally {
                ComHelper.Release(fields, rs, ws, workspaces, dbEngine, db);
                app?.Quit(Access.AcQuitOption.acQuitSaveNone);
                ComHelper.Release(app);
            }
        }

    }
}