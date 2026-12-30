namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// Parses UI Automation accessible names produced by VBE7's native Locals and Watches windows
/// across all Office UI languages (#533).
///
/// VBE7 builds each row's accessible name by interleaving its localized column headers with cell
/// values, for example:
///   English Locals:  "Expression counter Value 42 Type Long"
///   Japanese Locals: "式 a 値 \"abcde\" 型 String"
///   English Watch:   " counter Value 42 Type Long Context Mod1.Test "
///   Japanese Watch:  " counter 値 42 型 Long コンテキスト Mod1.Test "
///
/// Callers may supply headers discovered live from the native window's UIA header items; when
/// unavailable (or unmatched), known localized VBE header tables are tried in turn.
/// </summary>
public static class DebuggerRowParser
{
    public readonly record struct ParsedLocalRow(string Expression, string Value, string Type);

    public readonly record struct ParsedWatchRow(string Expression, string Value, string Type, string Context);

    public readonly record struct LocalRowHeaders(string Expression, string Value, string Type);

    public readonly record struct WatchRowHeaders(string Value, string Type, string Context);

    private static readonly LocalRowHeaders[] KnownLocalHeaders =
    [
        new("Expression", "Value", "Type"), // English
        new("式", "値", "型"), // Japanese
        new("Ausdruck", "Wert", "Typ"), // German
        new("Expression", "Valeur", "Type"), // French
        new("Expresión", "Valor", "Tipo"), // Spanish
        new("Espressione", "Valore", "Tipo"), // Italian
        new("Expressão", "Valor", "Tipo"), // Portuguese
        new("Выражение", "Значение", "Тип"), // Russian
        new("表达式", "值", "类型"), // Chinese (Simplified)
        new("運算式", "值", "類型"), // Chinese (Traditional)
        new("運算式", "值", "型態"), // Chinese (Traditional alt)
        new("식", "값", "형식"), // Korean
        new("Expressie", "Waarde", "Type"), // Dutch
        new("Wyrażenie", "Wartość", "Typ"), // Polish
        new("İfade", "Değer", "Tür"), // Turkish
        new("Uttryck", "Värde", "Typ"), // Swedish
        new("Udtryk", "Værdi", "Type"), // Danish
        new("Uttrykk", "Verdi", "Type"), // Norwegian
        new("Lauseke", "Arvo", "Tyyppi"), // Finnish
        new("Výraz", "Hodnota", "Typ"), // Czech
        new("Kifejezés", "Érték", "Típus"), // Hungarian
        new("التعبير", "القيمة", "النوع"), // Arabic
        new("ביטוי", "ערך", "סוג") // Hebrew
    ];
    private static readonly WatchRowHeaders[] KnownWatchHeaders =
    [
        new("Value", "Type", "Context"), // English
        new("値", "型", "対象"), // Japanese (Office / Excel VBE7 #545)
        new("値", "型", "コンテキスト"), // Japanese alt
        new("値", "型", "適用範囲"), // Japanese alt
        new("値", "型", "有効範囲"), // Japanese alt
        new("Wert", "Typ", "Kontext"), // German
        new("Valeur", "Type", "Contexte"), // French
        new("Valor", "Tipo", "Contexto"), // Spanish / Portuguese
        new("Valore", "Tipo", "Contesto"), // Italian
        new("Значение", "Тип", "Контекст"), // Russian
        new("值", "类型", "上下文"), // Chinese (Simplified)
        new("值", "类型", "范围"), // Chinese (Simplified alt)
        new("值", "类型", "目标"), // Chinese (Simplified alt)
        new("值", "類型", "內容"), // Chinese (Traditional)
        new("值", "類型", "對象"), // Chinese (Traditional alt)
        new("值", "類型", "範圍"), // Chinese (Traditional alt)
        new("值", "類型", "情境"), // Chinese (Traditional alt)
        new("值", "型態", "內容"), // Chinese (Traditional alt)
        new("값", "형식", "컨텍스트"), // Korean
        new("값", "형식", "대상"), // Korean alt
        new("값", "형식", "범위"), // Korean alt
        new("Waarde", "Type", "Context"), // Dutch
        new("Wartość", "Typ", "Kontekst"), // Polish
        new("Değer", "Tür", "Bağlam"), // Turkish
        new("Värde", "Typ", "Sammanhang"), // Swedish
        new("Værdi", "Type", "Kontekst"), // Danish
        new("Verdi", "Type", "Kontekst"), // Norwegian
        new("Arvo", "Tyyppi", "Konteksti"), // Finnish
        new("Hodnota", "Typ", "Kontext"), // Czech
        new("Érték", "Típus", "Környezet"), // Hungarian
        new("القيمة", "النوع", "السياق"), // Arabic
        new("ערך", "סוג", "הקשר") // Hebrew
    ];

    public static ParsedLocalRow? ParseLocalRow(string text, LocalRowHeaders? liveHeaders = null)
    {
        if (string.IsNullOrEmpty(text))
        {
            return null;
        }

        if (liveHeaders is { } live && TryParseLocalRow(text, live) is { } fromLive)
        {
            return fromLive;
        }

        foreach (var candidate in KnownLocalHeaders)
        {
            if (TryParseLocalRow(text, candidate) is { } matched)
            {
                return matched;
            }
        }

        return null;
    }

    public static ParsedWatchRow? ParseWatchRow(string text, WatchRowHeaders? liveHeaders = null)
    {
        if (string.IsNullOrEmpty(text))
        {
            return null;
        }

        if (liveHeaders is { } live && TryParseWatchRow(text, live) is { } fromLive)
        {
            return fromLive;
        }

        foreach (var candidate in KnownWatchHeaders)
        {
            if (TryParseWatchRow(text, candidate) is { } matched)
            {
                return matched;
            }
        }

        return null;
    }

    private static ParsedLocalRow? TryParseLocalRow(string text, LocalRowHeaders headers)
    {
        if (
            string.IsNullOrWhiteSpace(headers.Expression)
            || string.IsNullOrWhiteSpace(headers.Value)
            || string.IsNullOrWhiteSpace(headers.Type)
        )
        {
            return null;
        }

        var expressionHeader = headers.Expression.Trim() + " ";
        var valueHeader = " " + headers.Value.Trim() + " ";
        var typeHeader = " " + headers.Type.Trim() + " ";

        if (!text.StartsWith(expressionHeader, StringComparison.Ordinal))
        {
            return null;
        }

        var valueAt = text.IndexOf(valueHeader, expressionHeader.Length, StringComparison.Ordinal);

        if (valueAt < 0)
        {
            return null;
        }

        var expression = text[expressionHeader.Length..valueAt];
        var valueStart = valueAt + valueHeader.Length;
        var typeAt = text.LastIndexOf(typeHeader, StringComparison.Ordinal);

        if (typeAt < valueStart - 1)
        {
            return null;
        }

        var value = (typeAt >= valueStart ? text[valueStart..typeAt] : string.Empty).TrimEnd();
        var type = text[(typeAt + typeHeader.Length)..].TrimEnd();

        if (expression.Length == 0)
        {
            // When an empty module or container (e.g. `ReadSQLData/ReadSQLData` with zero
            // module-level variables) is expanded, VBE7 inserts a child placeholder row whose
            // Expression and Type are blank and whose Value is `<No Variables>` (or its localized
            // equivalent `<...>`). Keeping that row lets RecoverTail continue past it to recover
            // following procedure locals instead of stopping early (#608).
            if (value.Length >= 3 && value[0] == '<' && value[^1] == '>' && type.Length == 0)
            {
                return new ParsedLocalRow(string.Empty, value, string.Empty);
            }

            return null;
        }

        return new ParsedLocalRow(expression, value, type);
    }

    private static ParsedWatchRow? TryParseWatchRow(string text, WatchRowHeaders headers)
    {
        if (
            string.IsNullOrWhiteSpace(headers.Value)
            || string.IsNullOrWhiteSpace(headers.Type)
            || string.IsNullOrWhiteSpace(headers.Context)
        )
        {
            return null;
        }

        var valueHeader = " " + headers.Value.Trim() + " ";
        var typeHeader = " " + headers.Type.Trim() + " ";
        var contextToken = headers.Context.Trim();
        var contextHeader = " " + contextToken + " ";
        var contextSuffix = " " + contextToken;

        var valueAt = text.IndexOf(valueHeader, StringComparison.Ordinal);

        if (valueAt < 0)
        {
            return null;
        }

        var expression = text[..valueAt].Trim();

        if (expression.Length == 0)
        {
            return null;
        }

        var valueStart = valueAt + valueHeader.Length;
        var contextAt = text.LastIndexOf(contextHeader, StringComparison.Ordinal);
        var contextHeaderLength = contextHeader.Length;

        if (contextAt < valueStart - 1 && text.EndsWith(contextSuffix, StringComparison.Ordinal))
        {
            contextAt = text.Length - contextSuffix.Length;
            contextHeaderLength = contextSuffix.Length;
        }

        if (contextAt < valueStart - 1)
        {
            return null;
        }

        var typeAt = text.LastIndexOf(typeHeader, contextAt, StringComparison.Ordinal);

        if (typeAt < valueStart - 1)
        {
            return null;
        }

        var typeStart = typeAt + typeHeader.Length;

        if (typeStart - 1 > contextAt)
        {
            return null;
        }

        var value = typeAt >= valueStart ? text[valueStart..typeAt].TrimEnd() : string.Empty;
        var type = contextAt >= typeStart ? text[typeStart..contextAt].TrimEnd() : string.Empty;
        var contextStart = contextAt + contextHeaderLength;
        var context = contextStart < text.Length ? text[contextStart..].TrimEnd() : string.Empty;

        return new ParsedWatchRow(expression, value, type, context);
    }
}
