using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public class DebuggerRowParserTests
{
    [Theory]
    [InlineData("Expression counter Value 42 Type Long", "counter", "42", "Long")]
    [InlineData("Expression a Value \"abcde\" Type String", "a", "\"abcde\"", "String")]
    [InlineData("Expression arr Value  Type Variant(1 to 3)", "arr", "", "Variant(1 to 3)")]
    [InlineData("Expression arr Value Type Variant", "arr", "", "Variant")]
    [InlineData("Expression s Value \"Value x Type y\" Type String", "s", "\"Value x Type y\"", "String")]
    [InlineData("式 a 値 \"abcde\" 型 String", "a", "\"abcde\"", "String")]
    [InlineData("式 n 値 12 型 Long", "n", "12", "Long")]
    [InlineData("式 arr 値  型 Variant(1 to 3)", "arr", "", "Variant(1 to 3)")]
    [InlineData("式 arr 値 型 Variant", "arr", "", "Variant")]
    [InlineData("式 s 値 \"値 と 型\" 型 String", "s", "\"値 と 型\"", "String")]
    [InlineData("Ausdruck zaehler Wert 7 Typ Long", "zaehler", "7", "Long")]
    [InlineData("Expression total Valeur 99 Type Double", "total", "99", "Double")]
    [InlineData("Expresión x Valor 1 Tipo Integer", "x", "1", "Integer")]
    [InlineData("Выражение x Значение 5 Тип Long", "x", "5", "Long")]
    [InlineData("表达式 x 值 10 类型 Long", "x", "10", "Long")]
    [InlineData("運算式 x 值 10 類型 Long", "x", "10", "Long")]
    [InlineData("식 x 값 10 형식 Long", "x", "10", "Long")]
    public void ParsesLocalizedLocalsRows(string raw, string expr, string val, string type)
    {
        var row = DebuggerRowParser.ParseLocalRow(raw);
        Assert.NotNull(row);
        Assert.Equal(expr, row.Value.Expression);
        Assert.Equal(val, row.Value.Value);
        Assert.Equal(type, row.Value.Type);
    }

    [Fact]
    public void ParsesLocalsRowWithCustomLiveHeaders()
    {
        var live = new DebuggerRowParser.LocalRowHeaders("Expresie", "Valoare", "Tip");
        var row = DebuggerRowParser.ParseLocalRow("Expresie total Valoare 123 Tip Long", live);
        Assert.NotNull(row);
        Assert.Equal("total", row.Value.Expression);
        Assert.Equal("123", row.Value.Value);
        Assert.Equal("Long", row.Value.Type);
    }

    [Theory]
    [InlineData("<No Variables>")]
    [InlineData("<変数がありません>")]
    [InlineData("")]
    public void RejectsIdleLocalsPlaceholders(string raw) => Assert.Null(DebuggerRowParser.ParseLocalRow(raw));

    [Theory]
    [InlineData("Expression  Value <No Variables> Type    ", "<No Variables>")]
    [InlineData("式  値 <変数がありません> 型    ", "<変数がありません>")]
    public void ParsesExpandedEmptyContainerPlaceholderRows(string raw, string expectedValue)
    {
        var row = DebuggerRowParser.ParseLocalRow(raw);
        Assert.NotNull(row);
        Assert.Equal(string.Empty, row.Value.Expression);
        Assert.Equal(expectedValue, row.Value.Value);
        Assert.Equal(string.Empty, row.Value.Type);
    }

    [Theory]
    [InlineData(
        " counter Value <Out of context> Type Empty Context BreakProbe.BreakHere ",
        "counter",
        "<Out of context>",
        "Empty",
        "BreakProbe.BreakHere"
    )]
    [InlineData(" counter 値 12 型 Long 対象 Mod1.Test ", "counter", "12", "Long", "Mod1.Test")]
    [InlineData(" 合計 値 100 型 Long 対象 Mod1.集計 ", "合計", "100", "Long", "Mod1.集計")]
    [InlineData(" counter 値 12 型 Long コンテキスト Mod1.Test ", "counter", "12", "Long", "Mod1.Test")]
    [InlineData(" a + 1 値 13 型 Long 適用範囲 Mod1.Test ", "a + 1", "13", "Long", "Mod1.Test")]
    [InlineData(" zaehler Wert 5 Typ Long Kontext Mod1.Test ", "zaehler", "5", "Long", "Mod1.Test")]
    [InlineData(" x 值 10 类型 Long 上下文 Mod1.Test ", "x", "10", "Long", "Mod1.Test")]
    [InlineData(" x 值 10 类型 Long 范围 Mod1.Test ", "x", "10", "Long", "Mod1.Test")]
    [InlineData(" x 值 10 類型 Long 對象 Mod1.Test ", "x", "10", "Long", "Mod1.Test")]
    [InlineData(" x 값 10 형식 Long 컨텍스트 Mod1.Test ", "x", "10", "Long", "Mod1.Test")]
    [InlineData(" x 값 10 형식 Long 대상 Mod1.Test ", "x", "10", "Long", "Mod1.Test")]
    public void ParsesLocalizedWatchRows(string raw, string expr, string val, string type, string context)
    {
        var row = DebuggerRowParser.ParseWatchRow(raw);
        Assert.NotNull(row);
        Assert.Equal(expr, row.Value.Expression);
        Assert.Equal(val, row.Value.Value);
        Assert.Equal(type, row.Value.Type);
        Assert.Equal(context, row.Value.Context);
    }

    [Fact]
    public void ParsesWatchRowWithCustomLiveHeaders()
    {
        var live = new DebuggerRowParser.WatchRowHeaders("Valoare", "Tip", "Context");
        var row = DebuggerRowParser.ParseWatchRow(" x Valoare 7 Tip Long Context Mod1.Run ", live);
        Assert.NotNull(row);
        Assert.Equal("x", row.Value.Expression);
        Assert.Equal("7", row.Value.Value);
        Assert.Equal("Long", row.Value.Type);
        Assert.Equal("Mod1.Run", row.Value.Context);
    }

    [Theory]
    [InlineData(" myarray(0) Value  Type Variant(0 to 18) Context  ", "myarray(0)", "", "Variant(0 to 18)", "")]
    [InlineData(" myarray(0) Value  Type Variant(0 to 18) Context", "myarray(0)", "", "Variant(0 to 18)", "")]
    [InlineData(
        " myarray(0,0) Value \"A0\" Type Variant/String Context ",
        "myarray(0,0)",
        "\"A0\"",
        "Variant/String",
        ""
    )]
    [InlineData(" myarray(0) 値  型 Variant(0 to 18) 対象", "myarray(0)", "", "Variant(0 to 18)", "")]
    public void ParsesExpandedWatchChildRowsWithEmptyContext(
        string raw,
        string expr,
        string val,
        string type,
        string context
    )
    {
        var row = DebuggerRowParser.ParseWatchRow(raw);
        Assert.NotNull(row);
        Assert.Equal(expr, row.Value.Expression);
        Assert.Equal(val, row.Value.Value);
        Assert.Equal(type, row.Value.Type);
        Assert.Equal(context, row.Value.Context);
    }
}
