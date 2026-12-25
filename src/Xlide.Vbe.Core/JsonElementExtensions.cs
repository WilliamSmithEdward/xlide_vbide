using System.Text.Json;

namespace Xlide.Vbe.Core;

/// <summary>
/// Null-safe, kind-checked property readers for <see cref="JsonElement"/> objects so message
/// handlers and parsers do not duplicate <c>TryGetProperty</c> + <c>ValueKind</c> guards.
/// </summary>
public static class JsonElementExtensions
{
    /// <summary>Returns the string value of <paramref name="propertyName"/>, or null if absent or not a JSON string.</summary>
    public static string? GetOptionalString(this JsonElement element, string propertyName) =>
        element.ValueKind == JsonValueKind.Object
            && element.TryGetProperty(propertyName, out var value)
            && value.ValueKind == JsonValueKind.String
            ? value.GetString()
            : null;

    /// <summary>Returns the non-empty string value of <paramref name="propertyName"/>, or null if absent, empty, or not a string.</summary>
    public static string? GetNonEmptyString(this JsonElement element, string propertyName) =>
        element.GetOptionalString(propertyName) is { Length: > 0 } text ? text : null;

    /// <summary>Returns the 32-bit integer value of <paramref name="propertyName"/>, or null if absent or not an Int32 number.</summary>
    public static int? GetOptionalInt32(this JsonElement element, string propertyName) =>
        element.ValueKind == JsonValueKind.Object
            && element.TryGetProperty(propertyName, out var value)
            && value.ValueKind == JsonValueKind.Number
            && value.TryGetInt32(out var number)
            ? number
            : null;

    /// <summary>Returns the 64-bit integer value of <paramref name="propertyName"/>, or null if absent or not an Int64 number.</summary>
    public static long? GetOptionalInt64(this JsonElement element, string propertyName) =>
        element.ValueKind == JsonValueKind.Object
            && element.TryGetProperty(propertyName, out var value)
            && value.ValueKind == JsonValueKind.Number
            && value.TryGetInt64(out var number)
            ? number
            : null;

    /// <summary>Returns the boolean value of <paramref name="propertyName"/>, or null if absent or not a JSON boolean.</summary>
    public static bool? GetOptionalBoolean(this JsonElement element, string propertyName) =>
        element.ValueKind == JsonValueKind.Object
            && element.TryGetProperty(propertyName, out var value)
            && value.ValueKind is JsonValueKind.True or JsonValueKind.False
            ? value.GetBoolean()
            : null;

    /// <summary>Returns true only when <paramref name="propertyName"/> exists and is JSON <c>true</c>.</summary>
    public static bool GetBooleanFlag(this JsonElement element, string propertyName) =>
        element.GetOptionalBoolean(propertyName) == true;

    /// <summary>Tries to get a property whose <see cref="JsonElement.ValueKind"/> equals <paramref name="kind"/>.</summary>
    public static bool TryGetPropertyOfKind(
        this JsonElement element,
        string propertyName,
        JsonValueKind kind,
        out JsonElement value
    )
    {
        if (
            element.ValueKind == JsonValueKind.Object
            && element.TryGetProperty(propertyName, out value)
            && value.ValueKind == kind
        )
        {
            return true;
        }

        value = default;
        return false;
    }
}
