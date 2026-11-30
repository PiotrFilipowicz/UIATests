using BenchmarkDotNet.Attributes;
using BenchmarkDotNet.Engines;
using System;
using System.IO;

using Access = Adapter.Office.Access;
using Excel = Adapter.Office.Excel;
using Outlook = Adapter.Office.Outlook;
using PowerPoint = Adapter.Office.PowerPoint;
using Word = Adapter.Office.Word;

namespace OfficeBenchmarks {

    // ---------------------------------------------------------
    // 1. WORD PIA BENCHMARK
    // ---------------------------------------------------------
    [SimpleJob(RunStrategy.Monitoring, warmupCount: 1, iterationCount: 5)]
    [MemoryDiagnoser]
    public class WordBench {
        private string _tempPdf;

        [GlobalSetup]
        public void Setup() => _tempPdf = Path.Combine(Path.GetTempPath(), "uia_bench_word.pdf");

        [Benchmark, STAThread]
        public void Word_Create1000Paragraphs_AndExportPdf() {
            Word.Application app = null;
            try {
                app = new Word.Application();
                var doc = app.Documents.Add();
                var range = doc.Content;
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
                app?.Quit(Word.WdSaveOptions.wdDoNotSaveChanges);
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

        public static void RunExcel(bool batched) {
            Excel.Application app = null;

            try {
                app = new Excel.Application();

                app.Visible = false;
                app.ScreenUpdating = false;
                app.DisplayAlerts = false;
                var workbooks = app.Workbooks;
                var wb = workbooks.Add();
                var ws = (Excel.Worksheet)wb.ActiveSheet;

                var tracker = app.ComBehavior!.Tracker;
                if (batched) {
                    var data = new object[Rows, Cols];
                    int cp = tracker.GetCheckPoint();
                    for (int r = 0; r < Rows; r++)
                        for (int c = 0; c < Cols; c++) {
                            data[r, c] = r * Cols + c;
                            tracker.MoveCheckPoint(cp);
                        }

                    var start = (Excel.Range)ws.Cells[1, 1];
                    var end = (Excel.Range)ws.Cells[Rows, Cols];
                    var rng = ws.Range(start, end);
                    rng.Value2 = data;
                    rng.Dispose();
                }
                else {
                    int cp = tracker.GetCheckPoint();
                    for (int r = 1; r <= Rows; r++)
                        for (int c = 1; c <= Cols; c++) {
                            ((Excel.Range)ws.Cells[r, c]).Value2 = r * Cols + c;
                            tracker.MoveCheckPoint(cp);
                        }
                }
                wb.Close(false);
            }
            finally {
                app?.Quit();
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
        public void Setup() => _tempPdf = Path.Combine(Path.GetTempPath(), "uia_bench_ppt.");

        [Benchmark, STAThread]
        public void PowerPoint_Create30Slides_AndExportPdf() {
            PowerPoint.Application app = null;
            try {
                app = new PowerPoint.Application();
                var presentations = app.Presentations;
                var pres = presentations.Add(Adapter.Office.Office.MsoTriState.msoFalse); // Headless window
                var slides = pres.Slides;

                for (int i = 1; i <= 30; i++) {
                    var slide = slides.Add(i, PowerPoint.PpSlideLayout.ppLayoutTitleOnly);
                    slide.Shapes.Title.TextFrame.TextRange.Text = $"Slide {i}";
                }

                pres.ExportAsFixedFormat(_tempPdf, PowerPoint.PpFixedFormatType.ppFixedFormatTypePDF);
                pres.Close();
            }
            finally {
                app?.Quit();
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

            try {
                app = new Outlook.Application();
                var ns = app.GetNamespace("MAPI");
                var inbox = ns.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderInbox);
                var tracker = app.ComBehavior!.Tracker;

                var inboxItems = inbox.Items;
                int cp = tracker.GetCheckPoint();
                foreach (var item in inboxItems) {
                    if (item is Outlook.MailItem mail)
                        _ = mail.Subject;
                    tracker.MoveCheckPoint(cp);
                }
                return inboxItems.Count;
            }
            finally {
                app?.ComBehavior.Tracker.Clear();
                app?.Dispose();
            }
        }
        [Benchmark(Baseline = true), STAThread]
        public int Outlook_EnumerateInbox_Table() {
            Outlook.Application app = null;
            try {
                app = new Outlook.Application();
                var ns = app.GetNamespace("MAPI");
                var inbox = ns.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderInbox);
                var table = inbox.GetTable();

                var tracker = app.ComBehavior!.Tracker;
                int cp = tracker.GetCheckPoint();
                int count = 0;
                while (!table.EndOfTable) {
                    var row = table.GetNextRow();
                    count++;
                    tracker.MoveCheckPoint(cp);
                }
                return count;
            }
            finally {
                app?.ComBehavior.Tracker.Clear();
                app?.Dispose();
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
            try {
                _dbPath = Path.Combine(Path.GetTempPath(), "uia_bench.accdb");
                if (File.Exists(_dbPath))
                    File.Delete(_dbPath);

                app = new Access.Application();
                app.NewCurrentDatabase(_dbPath);
                app.CurrentDb().Execute("CREATE TABLE BenchItems (Id COUNTER PRIMARY KEY, Label TEXT(100))");
                app.CloseCurrentDatabase();
            }
            finally {
                app?.Quit();
            }
        }

        [Benchmark, STAThread]
        public void Access_Insert1000Rows_DaoTransaction() {
            Access.Application app = null;
            try {
                app = new Access.Application();
                app.Visible = false;
                app.OpenCurrentDatabase(_dbPath);
                Adapter.Office.DAO.Database db = app.CurrentDb();
                Adapter.Office.DAO.Workspace ws = app.DBEngine.Workspaces[0];

                ws.BeginTrans();
                Adapter.Office.DAO.Recordset rs = db.OpenRecordset("BenchItems");

                var tracker = app.ComBehavior!.Tracker;
                int cp = tracker.GetCheckPoint();

                for (int i = 0; i < 1000; i++) {
                    rs.AddNew();
                    rs.Fields["Label"].Value = $"Row {i}";
                    rs.Update();
                    tracker.MoveCheckPoint(cp);
                }
                ws.CommitTrans();
                rs.Close();
                app.CloseCurrentDatabase();
            }
            finally {
                app?.Quit();
            }
        }
    }
}