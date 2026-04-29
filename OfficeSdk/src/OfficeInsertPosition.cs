namespace OfficeSdk;

/// <summary>
/// Public SDK model describing where a new element should be inserted.
/// </summary>
public sealed class OfficeInsertPosition
{
    public int? Index { get; init; }
    public string? After { get; init; }
    public string? Before { get; init; }

    public static OfficeInsertPosition AtIndex(int index) => new() { Index = index };
    public static OfficeInsertPosition AfterElement(string path) => new() { After = path };
    public static OfficeInsertPosition BeforeElement(string path) => new() { Before = path };
}
