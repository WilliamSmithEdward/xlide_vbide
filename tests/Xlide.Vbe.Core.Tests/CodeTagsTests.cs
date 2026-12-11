using Xlide.Vbe.Core.Vba;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public sealed class CodeTagsTests
{
    [Fact]
    public void ScanRecognizesAllBuiltInTagsWithOptionalLeadingSpacesAndColons()
    {
        var source = string.Join("\r\n", [
            "Option Explicit",
            "'TODO add input check",
            "'   todo: handle empty string",
            "'BUG off-by-one in loop",
            "'  FIXME: replace O(n^2) scan",
            "'NOTE keep 1-based indexing",
            "'HACK workaround for host focus",
            "'tag quick bookmark note",
            "'  TAG: another tag",
        ]);

        var tags = CodeTags.Scan(source);

        Assert.Equal(8, tags.Count);
        Assert.Equal(new CodeTag(2, 2, "TODO", null, null, "add input check"), tags[0]);
        Assert.Equal(new CodeTag(3, 5, "TODO", null, null, "handle empty string"), tags[1]);
        Assert.Equal(new CodeTag(4, 2, "BUG", null, null, "off-by-one in loop"), tags[2]);
        Assert.Equal(new CodeTag(5, 4, "FIXME", null, null, "replace O(n^2) scan"), tags[3]);
        Assert.Equal(new CodeTag(6, 2, "NOTE", null, null, "keep 1-based indexing"), tags[4]);
        Assert.Equal(new CodeTag(7, 2, "HACK", null, null, "workaround for host focus"), tags[5]);
        Assert.Equal(new CodeTag(8, 2, "TAG", null, null, "quick bookmark note"), tags[6]);
        Assert.Equal(new CodeTag(9, 4, "TAG", null, null, "another tag"), tags[7]);
    }

    [Fact]
    public void ScanParsesPipeCategoryAndSubcategoryPreservingCase()
    {
        var source = string.Join("\n", [
            "'TODO|Feature add dark mode",
            "'TODO|Feature|UI: polish button alignment",
            "'  bug|Critical|Memory leak on close",
            "'NOTE|Blain keep sorted",
            "'TAG|v1.2|Front-End review spacing",
            "'HACK|Permanent",
        ]);

        var tags = CodeTags.Scan(source);

        Assert.Equal(6, tags.Count);
        Assert.Equal(new CodeTag(1, 2, "TODO", "Feature", null, "add dark mode"), tags[0]);
        Assert.Equal(new CodeTag(2, 2, "TODO", "Feature", "UI", "polish button alignment"), tags[1]);
        Assert.Equal(new CodeTag(3, 4, "BUG", "Critical", "Memory", "leak on close"), tags[2]);
        Assert.Equal(new CodeTag(4, 2, "NOTE", "Blain", null, "keep sorted"), tags[3]);
        Assert.Equal(new CodeTag(5, 2, "TAG", "v1.2", "Front-End", "review spacing"), tags[4]);
        Assert.Equal(new CodeTag(6, 2, "HACK", "Permanent", null, ""), tags[5]);
    }

    [Fact]
    public void ScanFindsInlineTrailingCommentsAndIgnoresStringLiterals()
    {
        var source = string.Join("\r\n", [
            "Sub Demo()",
            "    Dim s As String",
            "    s = \"'TODO inside string\"",
            "    s = \"quoted \"\"'BUG\"\" still string\" ' FIXME|Parser real trailing tag",
            "    Debug.Print s 'TODO",
            "End Sub",
        ]);

        var tags = CodeTags.Scan(source);

        Assert.Equal(2, tags.Count);
        Assert.Equal(4, tags[0].Line);
        Assert.Equal(42, tags[0].Column);
        Assert.Equal("FIXME", tags[0].Tag);
        Assert.Equal("Parser", tags[0].Category);
        Assert.Equal("real trailing tag", tags[0].Text);

        Assert.Equal(5, tags[1].Line);
        Assert.Equal(20, tags[1].Column);
        Assert.Equal("TODO", tags[1].Tag);
        Assert.Equal("", tags[1].Text);
    }

    [Fact]
    public void ScanSkipsXmlDocCommentsAnnotationsPartialWordsMalformedPipesAndCarriedComments()
    {
        var source = string.Join("\n", [
            "''' <summary>TODO in doc comment</summary>",
            "''' TODO in doc comment",
            "'@Description(\"TODO in annotation\")",
            "' Notes on performance",
            "' bug-free implementation",
            "' TODO| trailing pipe with empty category",
            "' TODO|Cat| empty subcategory",
            "' TODO|Cat|Sub|Extra too many pipes",
            "' ordinary comment _",
            "' TODO inside carried continuation",
            "Rem TODO in Rem comment",
            "'TODO real tag after carried comment ends",
        ]);

        var tags = CodeTags.Scan(source);

        var only = Assert.Single(tags);
        Assert.Equal(12, only.Line);
        Assert.Equal("TODO", only.Tag);
        Assert.Equal("real tag after carried comment ends", only.Text);
    }
}
