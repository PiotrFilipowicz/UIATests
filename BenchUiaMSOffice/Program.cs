using BenchmarkDotNet.Attributes;
using BenchmarkDotNet.Running;
using System;

public class Program {
    public static void Main(string[] args) {
#if DEBUG
        var accessBenchmarks = new OfficeBenchmarks.AccessBench();
        accessBenchmarks.Setup();
        accessBenchmarks.Access_Insert1000Rows_DaoTransaction();

        var outlookBenchmarks = new OfficeBenchmarks.OutlookBench();
        outlookBenchmarks.Outlook_EnumerateInbox_Table();
        outlookBenchmarks.Outlook_EnumerateInbox_ItemsLoop();

        var excelBenchmarks = new OfficeBenchmarks.ExcelBench();
        excelBenchmarks.Excel_WriteCells_Chatty();
        excelBenchmarks.Excel_WriteCells_Batched2DArray();

        var wordBenchmarks = new OfficeBenchmarks.WordBench();
        wordBenchmarks.Setup();
        wordBenchmarks.Word_Create1000Paragraphs_AndExportPdf();

        var powerPointBenchmarks = new OfficeBenchmarks.PowerPointBench();
        powerPointBenchmarks.Setup();
        powerPointBenchmarks.PowerPoint_Create30Slides_AndExportPdf();
#else
        BenchmarkSwitcher.FromAssembly(typeof(Program).Assembly).Run(args);
#endif
    }
}

