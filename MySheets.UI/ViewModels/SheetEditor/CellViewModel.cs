using System;
using Avalonia;
using Avalonia.Layout;
using Avalonia.Media;
using CommunityToolkit.Mvvm.ComponentModel;
using MySheets.Core.Common;
using MySheets.Core.Domain;

namespace MySheets.UI.ViewModels.SheetEditor;

public class CellViewModel : ObservableObject
{
    private readonly Cell _model;
    private readonly Worksheet _sheet;
    private readonly SheetViewModel _parentVm;
    private string? _cachedBorderText;
    private Thickness _cachedBorderThickness;

    public CellViewModel(Cell model, Worksheet sheet, ColumnViewModel column, SheetViewModel parentVm)
    {
        _model = model;
        _sheet = sheet;
        _parentVm = parentVm;
        Column = column;
    }

    public ColumnViewModel Column { get; }

    public int Row => _model.Row;

    public int Col => _model.Col;

    public string Expression
    {
        get => _model.Expression;
        set
        {
            if (_model.Expression != value)
            {
                var oldValue = _model.Expression;
                var newValue = value;

                _parentVm.History.Execute(new CellEditAction(
                    oldValue,
                    newValue,
                    val =>
                    {
                        _sheet.SetCell(_model.Row, _model.Col, val);
                        OnPropertyChanged(nameof(Expression));
                    }));

                _sheet.SetCell(_model.Row, _model.Col, newValue);
                OnPropertyChanged();
            }
        }
    }

    public double FontSize
    {
        get => _model.FontSize;
        set
        {
            if (Math.Abs(_model.FontSize - value) > 0.01)
            {
                CaptureStyleChange(_model.FontSize, value, v =>
                {
                    _model.FontSize = v;
                    OnPropertyChanged(nameof(FontSize));
                });
                _model.FontSize = value;
                OnPropertyChanged();
            }
        }
    }

    public string NumberFormat => _model.NumberFormat;

    public string Value => CellNumberFormatter.Format(_model);

    internal double? LiteralNumber => _model.Type == CellType.Number && _model.Value is double number && double.IsFinite(number)
        ? number : null;

    internal void AdjustDecimals(int delta) =>
        SetNumberFormat(CellNumberFormatter.AdjustDecimals(NumberFormat, delta, _model.Value));

    public void SetNumberFormat(string format)
    {
        if (NumberFormat == format) return;

        void Apply(string value)
        {
            _model.NumberFormat = value;
            OnPropertyChanged(nameof(NumberFormat));
            OnPropertyChanged(nameof(Value));
        }

        CaptureStyleChange(NumberFormat, format, Apply);
        Apply(format);
    }

    public bool IsBold
    {
        get => _model.IsBold;
        set
        {
            if (_model.IsBold != value)
            {
                CaptureStyleChange(_model.IsBold, value, v =>
                {
                    _model.IsBold = v;
                    OnPropertyChanged(nameof(IsBold));
                    OnPropertyChanged(nameof(FontWeight));
                });
                _model.IsBold = value;
                OnPropertyChanged();
                OnPropertyChanged(nameof(FontWeight));
            }
        }
    }

    public FontWeight FontWeight => IsBold ? FontWeight.Bold : FontWeight.Normal;

    public bool IsItalic
    {
        get => _model.IsItalic;
        set
        {
            if (_model.IsItalic != value)
            {
                CaptureStyleChange(_model.IsItalic, value, v =>
                {
                    _model.IsItalic = v;
                    OnPropertyChanged(nameof(IsItalic));
                    OnPropertyChanged(nameof(FontStyle));
                });
                _model.IsItalic = value;
                OnPropertyChanged();
                OnPropertyChanged(nameof(FontStyle));
            }
        }
    }

    public FontStyle FontStyle => IsItalic ? FontStyle.Italic : FontStyle.Normal;

    public string TextColor => _model.TextColor;
    public string BackgroundColor => _model.BackgroundColor;
    public string RawBorderThickness => _model.BorderThickness;
    public string RawTextAlignment => _model.TextAlignment;

    public IBrush Foreground => ParseBrush(TextColor, Brushes.Black);
    public IBrush Background => ParseBrush(BackgroundColor, Brushes.Transparent);

    private static IBrush ParseBrush(string? text, IBrush fallback)
    {
        if (string.IsNullOrWhiteSpace(text))
        {
            return fallback;
        }
        try
        {
            return Brush.Parse(text);
        }
        catch (Exception ex) when (ex is FormatException or ArgumentException or OverflowException)
        {
            return fallback;
        }
    }

    public Thickness BorderThickness
    {
        get
        {
            var text = RawBorderThickness;
            if (_cachedBorderText != text)
            {
                _cachedBorderText = text;
                _cachedBorderThickness = ParseBorderThickness(text);
            }
            return _cachedBorderThickness;
        }
    }

    private static Thickness ParseBorderThickness(string? text)
    {
        if (string.IsNullOrWhiteSpace(text) || text == SheetStyleDefaults.BorderThickness)
        {
            return default;
        }
        try
        {
            var border = Thickness.Parse(text);
            return IsValid(border.Left) && IsValid(border.Top) && IsValid(border.Right) && IsValid(border.Bottom)
                ? border : default;
        }
        catch (Exception ex) when (ex is FormatException or ArgumentException or OverflowException)
        {
            return default;
        }

        static bool IsValid(double side) => double.IsFinite(side) && side >= 0;
    }

    public HorizontalAlignment CellAlignment
    {
        get
        {
            return _model.TextAlignment switch
            {
                "Center" => HorizontalAlignment.Center,
                "Right" => HorizontalAlignment.Right,
                _ => HorizontalAlignment.Left
            };
        }
        set
        {
            string newVal = value.ToString();
            if (_model.TextAlignment != newVal)
            {
                CaptureStyleChange(_model.TextAlignment, newVal, v =>
                {
                    _model.TextAlignment = v;
                    OnPropertyChanged(nameof(CellAlignment));
                });
                _model.TextAlignment = newVal;
                OnPropertyChanged();
            }
        }
    }

    public void SetTextColor(string colorHex)
    {
        if (_model.TextColor != colorHex)
        {
            CaptureStyleChange(_model.TextColor, colorHex, v =>
            {
                _model.TextColor = v;
                OnPropertyChanged(nameof(Foreground));
            });
            _model.TextColor = colorHex;
            OnPropertyChanged(nameof(Foreground));
        }
    }

    public void SetBackgroundColor(string colorHex)
    {
        if (_model.BackgroundColor != colorHex)
        {
            CaptureStyleChange(_model.BackgroundColor, colorHex, v =>
            {
                _model.BackgroundColor = v;
                OnPropertyChanged(nameof(Background));
            });
            _model.BackgroundColor = colorHex;
            OnPropertyChanged(nameof(Background));
        }
    }

    public void SetBorder(string thickness)
    {
        if (_model.BorderThickness != thickness)
        {
            CaptureStyleChange(_model.BorderThickness, thickness, v =>
            {
                _model.BorderThickness = v;
                OnPropertyChanged(nameof(BorderThickness));
                _parentVm.NotifyBordersChanged();
            });
            _model.BorderThickness = thickness;
            OnPropertyChanged(nameof(BorderThickness));
            _parentVm.NotifyBordersChanged();
        }
    }

    private void CaptureStyleChange<T>(T oldVal, T newVal, Action<T> apply)
    {
        _parentVm.History.Execute(new CellStyleAction<T>(oldVal, newVal, apply));
    }

    public void Refresh()
    {
        bool borderChanged = _cachedBorderText != RawBorderThickness;
        OnPropertyChanged(nameof(IsBold));
        OnPropertyChanged(nameof(IsItalic));
        OnPropertyChanged(nameof(Value));
        OnPropertyChanged(nameof(NumberFormat));
        OnPropertyChanged(nameof(Expression));
        OnPropertyChanged(nameof(FontSize));
        OnPropertyChanged(nameof(FontWeight));
        OnPropertyChanged(nameof(FontStyle));
        OnPropertyChanged(nameof(Foreground));
        OnPropertyChanged(nameof(Background));
        OnPropertyChanged(nameof(BorderThickness));
        OnPropertyChanged(nameof(CellAlignment));
        if (borderChanged)
        {
            _parentVm.NotifyBordersChanged();
        }
    }
}
