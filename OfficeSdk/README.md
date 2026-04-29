# OfficeSdk

Open XML based Office document SDK extracted from the [`officecli`](https://github.com/iOfficeAI/OfficeCLI) core handlers.

## What It Is

`OfficeSdk` is a .NET class library for reading and writing:

- Word `.docx`
- Excel `.xlsx`
- PowerPoint `.pptx`

It wraps the extracted `officecli` core handlers behind a smaller SDK-style API, so you can use it from a normal C# application without going through the CLI.

## Public API

Primary public types:

- `OfficeSdk.OfficeDocuments.Create(path)`
- `OfficeSdk.OfficeDocuments.Open(path, editable: false)`
- `OfficeSdk.OfficeDocuments.OpenRead(path)`
- `OfficeSdk.OfficeDocuments.OpenWrite(path)`
- `OfficeSdk.OfficeDocument`
- `OfficeSdk.OfficeNode`
- `OfficeSdk.OfficeInsertPosition`
- `OfficeSdk.OfficeValidationError`

The low-level extracted `OfficeCli.*` implementation types are intentionally hidden from the public SDK surface.

## Reference From Another C# Project

If your application is in the same repository, add a project reference:

```xml
<ItemGroup>
  <ProjectReference Include="..\OfficeSdk\OfficeSdk.csproj" />
</ItemGroup>
```

Then import the namespace:

```csharp
using OfficeSdk;
```

## Create A New Document
Create a blank Office file from the extension:

```csharp
OfficeDocuments.Create("demo.docx");
OfficeDocuments.Create("demo.xlsx");
OfficeDocuments.Create("demo.pptx");
```

## Open A Document

Read-only:

```csharp
using var doc = OfficeDocuments.OpenRead("demo.docx");
```

Editable:

```csharp
using var doc = OfficeDocuments.OpenWrite("demo.docx");
```

Generic open:

```csharp
using var doc = OfficeDocuments.Open("demo.docx", editable: true);
```

## Add Content

Word paragraph:

```csharp
using OfficeSdk;

OfficeDocuments.Create("demo.docx");

using var doc = OfficeDocuments.OpenWrite("demo.docx");
doc.Add("/body", "paragraph", properties: new Dictionary<string, string>
{
    ["text"] = "Hello OfficeSdk"
});
```

PowerPoint slide and shape:

```csharp
OfficeDocuments.Create("demo.pptx");

using var deck = OfficeDocuments.OpenWrite("demo.pptx");
deck.Add("/", "slide", properties: new Dictionary<string, string>
{
    ["title"] = "OfficeSdk Demo"
});

deck.Add("/slide[1]", "shape", properties: new Dictionary<string, string>
{
    ["text"] = "Created from C#",
    ["x"] = "2cm",
    ["y"] = "5cm",
    ["width"] = "20cm",
    ["height"] = "2cm"
});
```

## Modify Existing Content

Update text in an existing Word run:

```csharp
using var doc = OfficeDocuments.OpenWrite("demo.docx");
doc.Set("/body/p[1]/r[1]", new Dictionary<string, string>
{
    ["text"] = "Updated title"
});
```

Update an Excel cell:

```csharp
using var book = OfficeDocuments.OpenWrite("demo.xlsx");
book.Set("/Sheet1/B2", new Dictionary<string, string>
{
    ["value"] = "130000"
});
```

Update a PowerPoint shape:

```csharp
using var deck = OfficeDocuments.OpenWrite("demo.pptx");
deck.Set("/slide[1]/shape[1]", new Dictionary<string, string>
{
    ["text"] = "Updated slide text"
});
```

## Read Content

Outline view:

```csharp
using var doc = OfficeDocuments.OpenRead("demo.docx");
var outline = doc.ViewAsOutline();
Console.WriteLine(outline);
```

Text view:

```csharp
var text = doc.ViewAsText();
Console.WriteLine(text);
```

Structured node access:

```csharp
var node = doc.Get("/body");
Console.WriteLine($"{node.Type} at {node.Path}");
```

Selector query:

```csharp
var nodes = doc.Query("p");
foreach (var node in nodes)
{
    Console.WriteLine(node.Path);
}
```

## Validate A Document

```csharp
using var doc = OfficeDocuments.OpenRead("demo.docx");
var errors = doc.Validate();

foreach (var error in errors)
{
    Console.WriteLine($"{error.ErrorType}: {error.Description}");
}
```

## Example Application

A runnable example project is included here:

- [ExampleApp/Program.cs](ExampleApp/Program.cs)
- [ExampleApp/README.md](/ExampleApp/README.md)

Run it with:

```bash
dotnet run --project "Office SDK/ExampleApp/ExampleApp.csproj"
```

It currently demonstrates:

- Creating new `.docx`, `.xlsx`, and `.pptx` files
- Reading outline and text views
- Opening existing files and modifying them

## Current Caveat

Builds currently emit a NuGet warning for:

- `OpenMcdf 3.1.2` `NU1902`

That warning does not block compilation or the sample app, but it should be addressed before formal distribution.

This project excludes CLI-only concerns such as installer, update checker, and watch server code.
