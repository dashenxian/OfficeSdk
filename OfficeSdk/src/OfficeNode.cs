namespace OfficeSdk;

/// <summary>
/// Public SDK model representing a document node.
/// </summary>
public sealed class OfficeNode
{
    public string Path { get; init; } = "";
    public string Type { get; init; } = "";
    public string? Text { get; init; }
    public string? Preview { get; init; }
    public string? Style { get; init; }
    public int ChildCount { get; init; }
    public IReadOnlyDictionary<string, object?> Format { get; init; } = new Dictionary<string, object?>();
    public IReadOnlyList<OfficeNode> Children { get; init; } = Array.Empty<OfficeNode>();
}
