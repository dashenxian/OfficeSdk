using OfficeSdk;

var outputDir = Path.Combine(AppContext.BaseDirectory, "output");
Directory.CreateDirectory(outputDir);

RunWordSample(outputDir);
RunExcelSample(outputDir);
RunPowerPointSample(outputDir);

static void RunWordSample(string outputDir)
{
    var docxPath = Path.Combine(outputDir, "demo.docx");
    OfficeDocuments.Create(docxPath);

    using (var doc = OfficeDocuments.OpenWrite(docxPath))
    {
        doc.Add("/body", "paragraph", properties: new Dictionary<string, string>
        {
            ["text"] = "Hello from OfficeSdk"
        });

        doc.Add("/body", "paragraph", properties: new Dictionary<string, string>
        {
            ["text"] = "This file was created and updated from a normal C# console app."
        });
    }

    using (var doc = OfficeDocuments.OpenWrite(docxPath))
    {
        doc.Set("/body/p[1]/r[1]", new Dictionary<string, string>
        {
            ["text"] = "Hello from OfficeSdk (updated)"
        });
    }

    using var docRead = OfficeDocuments.OpenRead(docxPath);
    Console.WriteLine("=== Word Sample ===");
    PrintCommonSummary(docRead);
    var root = docRead.Get("/body");
    Console.WriteLine($"Root node: {root.Type} at {root.Path}");
    Console.WriteLine();
}

static void RunExcelSample(string outputDir)
{
    var xlsxPath = Path.Combine(outputDir, "demo.xlsx");
    OfficeDocuments.Create(xlsxPath);

    using (var doc = OfficeDocuments.OpenWrite(xlsxPath))
    {
        doc.Set("/Sheet1/A1", new Dictionary<string, string> { ["value"] = "Quarter" });
        doc.Set("/Sheet1/B1", new Dictionary<string, string> { ["value"] = "Revenue" });
        doc.Set("/Sheet1/A2", new Dictionary<string, string> { ["value"] = "Q1" });
        doc.Set("/Sheet1/B2", new Dictionary<string, string> { ["value"] = "125000" });
        doc.Set("/Sheet1/A3", new Dictionary<string, string> { ["value"] = "Q2" });
        doc.Set("/Sheet1/B3", new Dictionary<string, string> { ["value"] = "148000" });
    }

    using (var doc = OfficeDocuments.OpenWrite(xlsxPath))
    {
        doc.Set("/Sheet1/B2", new Dictionary<string, string> { ["value"] = "130000" });
    }

    using var docRead = OfficeDocuments.OpenRead(xlsxPath);
    Console.WriteLine("=== Excel Sample ===");
    PrintCommonSummary(docRead);
    var sheet = docRead.Get("/Sheet1");
    Console.WriteLine($"Sheet node: {sheet.Type} at {sheet.Path}");
    Console.WriteLine();
}

static void RunPowerPointSample(string outputDir)
{
    var pptxPath = Path.Combine(outputDir, "demo.pptx");
    OfficeDocuments.Create(pptxPath);

    using (var doc = OfficeDocuments.OpenWrite(pptxPath))
    {
        doc.Add("/", "slide", properties: new Dictionary<string, string>
        {
            ["title"] = "OfficeSdk Demo"
        });

        doc.Add("/slide[1]", "shape", properties: new Dictionary<string, string>
        {
            ["text"] = "Created from a normal C# project",
            ["x"] = "2cm",
            ["y"] = "5cm",
            ["width"] = "20cm",
            ["height"] = "2cm"
        });
    }

    using (var doc = OfficeDocuments.OpenWrite(pptxPath))
    {
        doc.Set("/slide[1]/shape[1]", new Dictionary<string, string>
        {
            ["text"] = "Created from a normal C# project (updated)"
        });
    }

    using var docRead = OfficeDocuments.OpenRead(pptxPath);
    Console.WriteLine("=== PowerPoint Sample ===");
    PrintCommonSummary(docRead);
    var slide = docRead.Get("/slide[1]");
    Console.WriteLine($"Slide node: {slide.Type} at {slide.Path}");
    Console.WriteLine();
}

static void PrintCommonSummary(OfficeDocument doc)
{
    Console.WriteLine($"File: {doc.Path}");
    Console.WriteLine($"Type: {doc.Type}");
    Console.WriteLine("Outline:");
    Console.WriteLine(doc.ViewAsOutline());
    Console.WriteLine("Text:");
    Console.WriteLine(doc.ViewAsText());
}
