using OfficeCli;
using OfficeCli.Handlers;

namespace OfficeSdk;

/// <summary>
/// Entry point for creating and opening Office documents.
/// </summary>
public static class OfficeDocuments
{
    /// <summary>
    /// Creates a blank Office document based on the file extension.
    /// </summary>
    public static void Create(string path) => BlankDocCreator.Create(path);

    /// <summary>
    /// Opens a document and returns the high-level SDK wrapper.
    /// </summary>
    public static OfficeDocument Open(string path, bool editable = false)
    {
        var handler = DocumentHandlerFactory.Open(path, editable);
        return new OfficeDocument(path, DetectType(path), editable, handler);
    }

    /// <summary>
    /// Opens a document in read-only mode.
    /// </summary>
    public static OfficeDocument OpenRead(string path) => Open(path, editable: false);

    /// <summary>
    /// Opens a document in editable mode.
    /// </summary>
    public static OfficeDocument OpenWrite(string path) => Open(path, editable: true);

    /// <summary>
    /// Detects the Office document type from the file extension.
    /// </summary>
    public static OfficeDocumentType DetectType(string path)
    {
        var ext = System.IO.Path.GetExtension(path).ToLowerInvariant();
        return ext switch
        {
            ".docx" => OfficeDocumentType.Word,
            ".xlsx" => OfficeDocumentType.Excel,
            ".pptx" => OfficeDocumentType.PowerPoint,
            _ => throw new ArgumentException($"Unsupported file type: {ext}. Supported: .docx, .xlsx, .pptx", nameof(path))
        };
    }
}
