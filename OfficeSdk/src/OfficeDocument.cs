using OfficeCli.Core;

namespace OfficeSdk;

/// <summary>
/// High-level SDK wrapper around the extracted officecli document handlers.
/// </summary>
public sealed class OfficeDocument : IDisposable
{
    private readonly IDocumentHandler _handler;

    internal OfficeDocument(string path, OfficeDocumentType type, bool editable, IDocumentHandler handler)
    {
        Path = path;
        Type = type;
        Editable = editable;
        _handler = handler;
    }

    /// <summary>
    /// Full path of the opened document.
    /// </summary>
    public string Path { get; }

    /// <summary>
    /// Detected document type based on file extension.
    /// </summary>
    public OfficeDocumentType Type { get; }

    /// <summary>
    /// Indicates whether the document was opened in editable mode.
    /// </summary>
    public bool Editable { get; }

    /// <summary>
    /// Returns a text-oriented view of the document.
    /// </summary>
    public string ViewAsText(int? startLine = null, int? endLine = null, int? maxLines = null, HashSet<string>? cols = null) =>
        _handler.ViewAsText(startLine, endLine, maxLines, cols);

    /// <summary>
    /// Returns an annotated text view of the document.
    /// </summary>
    public string ViewAsAnnotated(int? startLine = null, int? endLine = null, int? maxLines = null, HashSet<string>? cols = null) =>
        _handler.ViewAsAnnotated(startLine, endLine, maxLines, cols);

    /// <summary>
    /// Returns a structural outline of the document.
    /// </summary>
    public string ViewAsOutline() => _handler.ViewAsOutline();

    /// <summary>
    /// Returns summary statistics for the document.
    /// </summary>
    public string ViewAsStats() => _handler.ViewAsStats();

    /// <summary>
    /// Gets a structured node by path.
    /// </summary>
    public OfficeNode Get(string path, int depth = 1) => MapNode(_handler.Get(path, depth));

    /// <summary>
    /// Queries document nodes using the handler selector syntax.
    /// </summary>
    public IReadOnlyList<OfficeNode> Query(string selector) => _handler.Query(selector).Select(MapNode).ToList();

    /// <summary>
    /// Sets properties on a node and returns any unsupported property names.
    /// </summary>
    public IReadOnlyList<string> Set(string path, IReadOnlyDictionary<string, string> properties) =>
        _handler.Set(path, new Dictionary<string, string>(properties, StringComparer.OrdinalIgnoreCase));

    /// <summary>
    /// Adds a new element under the target parent path.
    /// </summary>
    public string Add(string parentPath, string type, OfficeInsertPosition? position = null, IReadOnlyDictionary<string, string>? properties = null) =>
        _handler.Add(parentPath, type, MapInsertPosition(position), properties == null
            ? new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            : new Dictionary<string, string>(properties, StringComparer.OrdinalIgnoreCase));

    /// <summary>
    /// Removes the element at the specified path.
    /// </summary>
    public string? Remove(string path) => _handler.Remove(path);

    /// <summary>
    /// Moves an element to a new parent or position.
    /// </summary>
    public string Move(string sourcePath, string? targetParentPath, OfficeInsertPosition? position = null) =>
        _handler.Move(sourcePath, targetParentPath, MapInsertPosition(position));

    /// <summary>
    /// Copies an element to a new parent or position.
    /// </summary>
    public string CopyFrom(string sourcePath, string targetParentPath, OfficeInsertPosition? position = null) =>
        _handler.CopyFrom(sourcePath, targetParentPath, MapInsertPosition(position));

    /// <summary>
    /// Returns raw XML for a package part or filtered worksheet view.
    /// </summary>
    public string Raw(string partPath, int? startRow = null, int? endRow = null, HashSet<string>? cols = null) =>
        _handler.Raw(partPath, startRow, endRow, cols);

    /// <summary>
    /// Applies an XPath-based raw XML mutation.
    /// </summary>
    public void RawSet(string partPath, string xpath, string action, string? xml = null) =>
        _handler.RawSet(partPath, xpath, action, xml);

    /// <summary>
    /// Adds a package part such as a chart, header, or footer.
    /// </summary>
    public (string RelId, string PartPath) AddPart(string parentPartPath, string partType, IReadOnlyDictionary<string, string>? properties = null) =>
        _handler.AddPart(parentPartPath, partType, properties == null
            ? null
            : new Dictionary<string, string>(properties, StringComparer.OrdinalIgnoreCase));

    /// <summary>
    /// Validates the document against the Open XML schema.
    /// </summary>
    public IReadOnlyList<OfficeValidationError> Validate() =>
        _handler.Validate().Select(e => new OfficeValidationError(e.ErrorType, e.Description, e.Path, e.Part)).ToList();

    /// <summary>
    /// Extracts the binary payload of a node to a file.
    /// </summary>
    public bool TryExtractBinary(string path, string destPath, out string? contentType, out long byteCount) =>
        _handler.TryExtractBinary(path, destPath, out contentType, out byteCount);

    /// <summary>
    /// Disposes the underlying document handler.
    /// </summary>
    public void Dispose() => _handler.Dispose();

    private static InsertPosition? MapInsertPosition(OfficeInsertPosition? position)
    {
        if (position == null) return null;
        return new InsertPosition
        {
            Index = position.Index,
            After = position.After,
            Before = position.Before
        };
    }

    private static OfficeNode MapNode(DocumentNode node) => new()
    {
        Path = node.Path,
        Type = node.Type,
        Text = node.Text,
        Preview = node.Preview,
        Style = node.Style,
        ChildCount = node.ChildCount,
        Format = new Dictionary<string, object?>(node.Format),
        Children = node.Children.Select(MapNode).ToList()
    };
}
