using System.Text.Json;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public class JsonElementExtensionsTests
{
    [Fact]
    public void ReadsTypedPropertiesAndIgnoresWrongKindsOrMissingKeys()
    {
        using var doc = JsonDocument.Parse(
            """
            {
              "name": "Module1",
              "empty": "",
              "count": 42,
              "big": 5000000000,
              "floatVal": 3.5,
              "enabled": true,
              "disabled": false,
              "items": [1, 2],
              "meta": { "nested": "ok" },
              "nullVal": null
            }
            """
        );
        var root = doc.RootElement;

        Assert.Equal("Module1", root.GetOptionalString("name"));
        Assert.Equal("", root.GetOptionalString("empty"));
        Assert.Null(root.GetOptionalString("count"));
        Assert.Null(root.GetOptionalString("missing"));

        Assert.Equal("Module1", root.GetNonEmptyString("name"));
        Assert.Null(root.GetNonEmptyString("empty"));
        Assert.Null(root.GetNonEmptyString("nullVal"));

        Assert.Equal(42, root.GetOptionalInt32("count"));
        Assert.Null(root.GetOptionalInt32("big"));
        Assert.Null(root.GetOptionalInt32("floatVal"));
        Assert.Null(root.GetOptionalInt32("name"));

        Assert.Equal(5000000000L, root.GetOptionalInt64("big"));
        Assert.Equal(42L, root.GetOptionalInt64("count"));
        Assert.Null(root.GetOptionalInt64("floatVal"));

        Assert.Equal(true, root.GetOptionalBoolean("enabled"));
        Assert.Equal(false, root.GetOptionalBoolean("disabled"));
        Assert.Null(root.GetOptionalBoolean("name"));
        Assert.True(root.GetBooleanFlag("enabled"));
        Assert.False(root.GetBooleanFlag("disabled"));
        Assert.False(root.GetBooleanFlag("missing"));

        Assert.True(root.TryGetPropertyOfKind("items", JsonValueKind.Array, out var items));
        Assert.Equal(2, items.GetArrayLength());
        Assert.False(root.TryGetPropertyOfKind("items", JsonValueKind.Object, out _));
        Assert.True(root.TryGetPropertyOfKind("meta", JsonValueKind.Object, out var meta));
        Assert.Equal("ok", meta.GetOptionalString("nested"));
    }

    [Fact]
    public void NonObjectElementsReturnDefaultsWithoutThrowing()
    {
        using var doc = JsonDocument.Parse("[1, 2, 3]");
        var arr = doc.RootElement;

        Assert.Null(arr.GetOptionalString("name"));
        Assert.Null(arr.GetNonEmptyString("name"));
        Assert.Null(arr.GetOptionalInt32("count"));
        Assert.Null(arr.GetOptionalInt64("count"));
        Assert.Null(arr.GetOptionalBoolean("flag"));
        Assert.False(arr.GetBooleanFlag("flag"));
        Assert.False(arr.TryGetPropertyOfKind("items", JsonValueKind.Array, out _));
    }
}
