namespace OfficeSdk;

/// <summary>
/// Public SDK model representing an Open XML validation error.
/// </summary>
public sealed record OfficeValidationError(
    string ErrorType,
    string Description,
    string? Path,
    string? Part);
