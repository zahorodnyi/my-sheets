using System;
using System.Text.RegularExpressions;
using MySheets.Core.Common;

namespace MySheets.UI.Views;

internal static partial class FormulaReferenceHelper
{
    [GeneratedRegex(@"^\$?[A-Za-z]+\$?[0-9]+(?::\$?[A-Za-z]+\$?[0-9]+)?$")]
    private static partial Regex ReferencePattern();

    public static (int Start, int Length)? GetTokenContext(string? text, int caret)
    {
        if (string.IsNullOrEmpty(text) || text[0] != '=')
        {
            return null;
        }
        caret = Math.Clamp(caret, 0, text.Length);
        // Both text and quoted sheet names escape their delimiter by doubling it.
        char quote = '\0';
        foreach (char c in text.AsSpan(0, caret))
        {
            if (c == quote) quote = '\0';
            else if (quote == '\0' && c is '"' or '\'') quote = c;
        }
        if (quote != '\0')
        {
            return null;
        }
        int index = caret - 1;
        while (index >= 0 && char.IsWhiteSpace(text[index]))
        {
            index--;
        }
        if (index < 0)
        {
            return null;
        }
        if ("+-*/(=,&<>^".Contains(text[index]))
        {
            return (caret, 0);
        }

        int start = index;
        int end = index + 1;
        while (start > 0 && IsReferenceChar(text[start - 1]))
        {
            start--;
        }
        while (end < text.Length && IsReferenceChar(text[end]))
        {
            end++;
        }
        // Never replace a sheet name that itself looks like an address (e.g. Sheet2).
        if ((end < text.Length && text[end] == '!') || !ReferencePattern().IsMatch(text.AsSpan(start, end - start)))
        {
            return null;
        }
        return (start, end - start);
    }

    private static bool IsReferenceChar(char value) => char.IsLetterOrDigit(value) || value is '$' or ':' or '_' or '.';

    public static (string Text, int Caret) Replace(string text, (int Start, int Length) token,
        int anchorRow, int anchorCol, int row, int col)
    {
        string reference = $"{CellReferenceUtility.GetColumnName(anchorCol)}{anchorRow + 1}";
        if (anchorRow != row || anchorCol != col)
        {
            reference += $":{CellReferenceUtility.GetColumnName(col)}{row + 1}";
        }
        return (text.Remove(token.Start, token.Length).Insert(token.Start, reference), token.Start + reference.Length);
    }
}
