using System;
using System.Collections.Generic;
using Avalonia;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Media.Immutable;
using CommunityToolkit.Mvvm.ComponentModel;
using MySheets.Core.Common;
using MySheets.Core.Domain;

namespace MySheets.UI.ViewModels.SheetEditor;

public class CellViewModel(Cell model, ColumnViewModel column, SheetViewModel sheet) : ObservableObject {
    private string? _cachedBorderText;
    private Thickness _cachedBorderThickness;

    public ColumnViewModel Column { get; } = column;
    public int Row => model.Row;
    public int Col => model.Col;

    public string Expression {
        get => model.Expression;
        set {
            if (model.Expression == value) return;

            sheet.History.Record(new CellEditAction(model.Expression, value, Apply));
            Apply(value);

            // The cell may be gone after its row or column was removed, even if they were added again.
            void Apply(string text) {
                if (sheet.Contains(this)) sheet.Worksheet.SetCell(Row, Col, text);
            }
        }
    }

    public string Value => CellNumberFormatter.Format(model);

    internal double? LiteralNumber =>
        model.Type == CellType.Number && model.Value is double number && double.IsFinite(number) ? number : null;

    public string NumberFormat => model.NumberFormat;

    public void SetNumberFormat(string format) =>
        ChangeStyle(NumberFormat, format, value => model.NumberFormat = value, nameof(Value));

    internal void AdjustDecimals(int delta) =>
        SetNumberFormat(CellNumberFormatter.AdjustDecimals(NumberFormat, delta, model.Value));

    public double FontSize {
        get => model.FontSize;
        set => ChangeStyle(FontSize, value, size => model.FontSize = size, nameof(FontSize));
    }

    public bool IsBold {
        get => model.IsBold;
        set => ChangeStyle(IsBold, value, bold => model.IsBold = bold, nameof(IsBold), nameof(FontWeight));
    }

    public FontWeight FontWeight => IsBold ? FontWeight.Bold : FontWeight.Normal;

    public bool IsItalic {
        get => model.IsItalic;
        set => ChangeStyle(IsItalic, value, italic => model.IsItalic = italic, nameof(IsItalic), nameof(FontStyle));
    }

    public FontStyle FontStyle => IsItalic ? FontStyle.Italic : FontStyle.Normal;

    public string TextColor => model.TextColor;
    public IBrush Foreground => ParseBrush(TextColor, Brushes.Black);

    public void SetTextColor(string color) =>
        ChangeStyle(TextColor, color, value => model.TextColor = value, nameof(Foreground));

    public string BackgroundColor => model.BackgroundColor;
    public IBrush Background => ParseBrush(BackgroundColor, Brushes.Transparent);

    public void SetBackgroundColor(string color) =>
        ChangeStyle(BackgroundColor, color, value => model.BackgroundColor = value, nameof(Background));

    private static IBrush ParseBrush(string? text, IBrush fallback) =>
        Color.TryParse(text, out var color) ? new ImmutableSolidColorBrush(color) : fallback;

    public HorizontalAlignment CellAlignment {
        get => model.TextAlignment switch {
            "Center" => HorizontalAlignment.Center,
            "Right" => HorizontalAlignment.Right,
            _ => HorizontalAlignment.Left
        };
        set => ChangeStyle(model.TextAlignment, value.ToString(), text => model.TextAlignment = text, nameof(CellAlignment));
    }

    public string RawBorderThickness => model.BorderThickness;

    // Drawing reads every border several times per frame.
    public Thickness BorderThickness {
        get {
            if (_cachedBorderText != RawBorderThickness) {
                _cachedBorderText = RawBorderThickness;
                _cachedBorderThickness = ParseBorderThickness(RawBorderThickness);
            }
            return _cachedBorderThickness;
        }
    }

    public void SetBorder(string thickness) => ChangeStyle(RawBorderThickness, thickness, value => {
        model.BorderThickness = value;
        sheet.NotifyBordersChanged();
    });

    private static Thickness ParseBorderThickness(string? text) {
        if (string.IsNullOrEmpty(text) || text == CellDefaults.BorderThickness) return default;
        try {
            var border = Thickness.Parse(text);
            return IsValid(border.Left) && IsValid(border.Top) && IsValid(border.Right) && IsValid(border.Bottom)
                ? border : default;
        }
        catch (FormatException) {
            return default;
        }

        static bool IsValid(double side) => double.IsFinite(side) && side >= 0;
    }

    private void ChangeStyle<T>(T oldValue, T newValue, Action<T> set, params string[] changedProperties) {
        if (EqualityComparer<T>.Default.Equals(oldValue, newValue)) return;

        sheet.History.Record(new CellStyleAction<T>(oldValue, newValue, Apply));
        Apply(newValue);

        void Apply(T value) {
            set(value);
            foreach (string property in changedProperties) OnPropertyChanged(property);
        }
    }

    internal void Refresh() {
        OnPropertyChanged(nameof(Value));
        OnPropertyChanged(nameof(Expression));
    }
}
