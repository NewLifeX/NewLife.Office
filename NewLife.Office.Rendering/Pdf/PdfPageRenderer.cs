using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using NewLife.Imaging;
using NewLife.Imaging.Drawing;
using NewLife.Imaging.Rendering;
using NewLife.Office.Pdf;

namespace NewLife.Office.Rendering.Pdf;

/// <summary>PDF 页面渲染器（单页）</summary>
/// <remarks>
/// 核心渲染管线：读取 PDF 页面内容流 → 解析操作符 → 执行图形状态机 → NewLife.Imaging 渲染画布绘制。
/// 支持文本（Tj/TJ）、路径（m/l/re/S/f）、颜色（G/g/RG/rg）等常用操作符。
/// </remarks>
internal sealed class PdfPageRenderer
{
    #region 字段
    private Byte[] _data = [];
    private PdfXRefTable _xref = null!;
    private PdfGraphicsState _state = null!;
    private RenderCanvas _canvas = null!;
    private PdfFontMapper _fontMapper = null!;
    #endregion

    #region 渲染入口
    /// <summary>渲染 PDF 单页到指定画布</summary>
    /// <param name="data">PDF 原始字节</param>
    /// <param name="xref">交叉引用表</param>
    /// <param name="pageIndex">页面索引（0-based）</param>
    /// <param name="canvas">渲染画布</param>
    /// <param name="width">画布宽度</param>
    /// <param name="height">画布高度</param>
    /// <param name="dpi">分辨率（DPI）</param>
    public void Render(Byte[] data, PdfXRefTable xref, Int32 pageIndex, RenderCanvas canvas, Int32 width, Int32 height, Int32 dpi)
    {
        _data = data;
        _xref = xref;
        _canvas = canvas;
        _fontMapper = new PdfFontMapper();

        var scale = dpi / 72f;
        _state = new PdfGraphicsState
        {
            PageHeight = height,
            PageMatrix = ImageMatrix.CreateScale(scale, scale),
            CTM = ImageMatrix.CreateScale(scale, scale),
        };

        canvas.Clear(ImageColor.White);

        // 获取页面对象号并读取内容流
        var pageObjNums = PdfPageContentLocator.GetPageObjectNumbers(_data);
        if (pageIndex >= pageObjNums.Count) return;

        var objNum = pageObjNums[pageIndex];
        var pageObj = PdfObjectParser.ReadObject(_data, _xref, objNum);
        if (pageObj is not DictObj pageDictObj) return;

        var contentStream = new PdfContentStream(_data, pageIndex);
        if (contentStream.Operators.Count > 0) ExecuteOperators(contentStream.Operators);
    }
    #endregion

#region 页面对象号与内容流
    #endregion

    #region 操作符执行
    private void ExecuteOperators(List<Operator> operators)
    {
        foreach (var op in operators)
        {
            ExecuteOperator(op);
        }
    }

    private void ExecuteOperator(Operator op)
    {
        switch (op.Name)
        {
            // ──── 图形状态 ────
            case "q": SaveState(); break;
            case "Q": RestoreState(); break;
            case "cm": Op_cm(op); break;
            case "w": Op_w(op); break;
            case "J": Op_J(op); break;
            case "j": Op_j(op); break;
            case "M": Op_M(op); break;
            case "d": Op_d(op); break;
            case "gs": break; // 扩展图形状态，暂跳过

            // ──── 颜色 ────
            case "G": Op_G(op); break;
            case "g": Op_g(op); break;
            case "RG": Op_RG(op); break;
            case "rg": Op_rg(op); break;
            case "K": Op_K(op); break;
            case "k": Op_k(op); break;

            // ──── 文本 ────
            case "BT": break; // 开始文本对象
            case "ET": break; // 结束文本对象
            case "Tf": Op_Tf(op); break;
            case "Td": Op_Td(op); break;
            case "TD": Op_TD(op); break;
            case "Tm": Op_Tm(op); break;
            case "T*": Op_Tstar(); break;
            case "Tj": Op_Tj(op); break;
            case "TJ": Op_TJ(op); break;
            case "Tc": Op_Tc(op); break;
            case "Tw": Op_Tw(op); break;
            case "Tz": Op_Tz(op); break;
            case "TL": Op_TL(op); break;
            case "Ts": Op_Ts(op); break;
            case "Tr": Op_Tr(op); break;
            case "'": Op_Tick(); break;

            // ──── 路径构造 ────
            case "m": Op_m(op); break;
            case "l": Op_l(op); break;
            case "re": Op_re(op); break;
            case "h": Op_h(); break;

            // ──── 路径绘制 ────
            case "S": Op_S(); break;
            case "s": Op_s(); break;
            case "f": case "F": Op_f(); break;
            case "f*": Op_f(); break; // 偶奇规则填充，简化处理
            case "B": Op_B(); break;
            case "b": Op_b(); break;
            case "B*": Op_B(); break;
            case "n": Op_n(); break;

            // ──── XObject ────
            // case "Do": 暂不支持（需解析 XObject 资源字典）

            // 忽略未知操作符
            default: break;
        }
    }
    #endregion

    #region 图形状态栈
    private readonly Stack<PdfGraphicsState> _stateStack = new();

    private void SaveState()
    {
        _stateStack.Push(_state.Clone());
    }

    private void RestoreState()
    {
        if (_stateStack.Count > 0)
            _state = _stateStack.Pop();
    }
    #endregion

    #region 操作符实现 - 图形
    private void Op_cm(Operator op)
    {
        if (op.Operands.Count < 6) return;
        var a = ToFloat(op.Operands[0]);
        var b = ToFloat(op.Operands[1]);
        var c = ToFloat(op.Operands[2]);
        var d = ToFloat(op.Operands[3]);
        var e = ToFloat(op.Operands[4]);
        var f = ToFloat(op.Operands[5]);

        var m = new ImageMatrix(a, b, c, d, e, f);
        _state.CTM = m.Multiply(_state.CTM);
    }

    private void Op_w(Operator op) { if (op.Operands.Count > 0) _state.LineWidth = ToFloat(op.Operands[0]); }
    private void Op_J(Operator op)
    {
        if (op.Operands.Count > 0)
        {
            _state.LineCap = (Int32)ToFloat(op.Operands[0]) switch
            {
                1 => RenderLineCap.Round,
                2 => RenderLineCap.Square,
                _ => RenderLineCap.Butt,
            };
        }
    }
    private void Op_j(Operator op)
    {
        if (op.Operands.Count > 0)
        {
            _state.LineJoin = (Int32)ToFloat(op.Operands[0]) switch
            {
                1 => RenderLineJoin.Round,
                2 => RenderLineJoin.Bevel,
                _ => RenderLineJoin.Miter,
            };
        }
    }
    private void Op_M(Operator op) { if (op.Operands.Count > 0) _state.MiterLimit = ToFloat(op.Operands[0]); }

    private void Op_d(Operator op)
    {
        if (op.Operands.Count < 2) return;
        // 操作数结构：[[dashArray] dashPhase]
        var dashCount = op.Operands.Count - 1;
        _state.DashPattern = new Single[dashCount];
        for (var i = 0; i < dashCount; i++)
            _state.DashPattern[i] = ToFloat(op.Operands[i]);
        _state.DashPhase = ToFloat(op.Operands[^1]);
    }
    #endregion

    #region 操作符实现 - 颜色
    private void Op_G(Operator op)  { var g = ToByte(op.Operands[0]); _state.StrokeColor = new ImageColor(g, g, g); }
    private void Op_g(Operator op)  { var g = ToByte(op.Operands[0]); _state.FillColor = new ImageColor(g, g, g); }
    private void Op_RG(Operator op) { if (op.Operands.Count >= 3) _state.StrokeColor = new ImageColor(ToByte(op.Operands[0]), ToByte(op.Operands[1]), ToByte(op.Operands[2])); }
    private void Op_rg(Operator op) { if (op.Operands.Count >= 3) _state.FillColor = new ImageColor(ToByte(op.Operands[0]), ToByte(op.Operands[1]), ToByte(op.Operands[2])); }
    private void Op_K(Operator op) { if (op.Operands.Count >= 4) { var r = (Byte)(255 * (1 - ToFloat(op.Operands[0])) * (1 - ToFloat(op.Operands[3]))); var g = (Byte)(255 * (1 - ToFloat(op.Operands[1])) * (1 - ToFloat(op.Operands[3]))); var b = (Byte)(255 * (1 - ToFloat(op.Operands[2])) * (1 - ToFloat(op.Operands[3]))); _state.StrokeColor = new ImageColor(r, g, b); } }
    private void Op_k(Operator op) { if (op.Operands.Count >= 4) { var r = (Byte)(255 * (1 - ToFloat(op.Operands[0])) * (1 - ToFloat(op.Operands[3]))); var g = (Byte)(255 * (1 - ToFloat(op.Operands[1])) * (1 - ToFloat(op.Operands[3]))); var b = (Byte)(255 * (1 - ToFloat(op.Operands[2])) * (1 - ToFloat(op.Operands[3]))); _state.FillColor = new ImageColor(r, g, b); } }
    #endregion

    #region 操作符实现 - 文本
    private void Op_Tf(Operator op)
    {
        if (op.Operands.Count < 2) return;
        _state.FontKey = op.Operands[0] is String s ? s : op.Operands[0].ToString();
        _state.FontSize = ToFloat(op.Operands[1]);
    }

    private void Op_Td(Operator op)
    {
        if (op.Operands.Count < 2) return;
        var tx = ToFloat(op.Operands[0]);
        var ty = ToFloat(op.Operands[1]);
        var m = ImageMatrix.CreateTranslation(tx, ty);
        _state.TextLineMatrix = m.Multiply(_state.TextLineMatrix);
        _state.TextMatrix = _state.TextLineMatrix;
    }

    private void Op_TD(Operator op)
    {
        if (op.Operands.Count < 2) return;
        _state.Leading = -ToFloat(op.Operands[1]);
        Op_Td(op);
    }

    private void Op_Tm(Operator op)
    {
        if (op.Operands.Count < 6) return;
        var a = ToFloat(op.Operands[0]);
        var b = ToFloat(op.Operands[1]);
        var c = ToFloat(op.Operands[2]);
        var d = ToFloat(op.Operands[3]);
        var e = ToFloat(op.Operands[4]);
        var f = ToFloat(op.Operands[5]);
        _state.TextMatrix = new ImageMatrix(a, b, c, d, e, f);
        _state.TextLineMatrix = _state.TextMatrix;
    }

    private void Op_Tstar()
    {
        var m = ImageMatrix.CreateTranslation(0, -_state.Leading);
        _state.TextLineMatrix = m.Multiply(_state.TextLineMatrix);
        _state.TextMatrix = _state.TextLineMatrix;
    }

    private void Op_Tj(Operator op)
    {
        if (op.Operands.Count < 1) return;
        var text = GetStringValue(op.Operands[0]);
        if (String.IsNullOrEmpty(text)) return;
        DrawText(text);
    }

    private void Op_TJ(Operator op)
    {
        // TJ 的操作数是数组：[ str num str num ... ]
        if (op.Operands.Count == 0) return;

        foreach (var operand in op.Operands)
        {
            if (operand is Object[] arr)
            {
                foreach (var item in arr)
                {
                    ProcessTJElement(item);
                }
            }
            else
            {
                ProcessTJElement(operand);
            }
        }
    }

    private void ProcessTJElement(Object element)
    {
        if (element is String str)
        {
            DrawText(str);
        }
        else if (element is PdfTextOperand textOperand)
        {
            ProcessTJElement(textOperand.Value);
        }
        else
        {
            var adjust = ToFloat(element);
            if (adjust < 0)
            {
                var m = ImageMatrix.CreateTranslation(-adjust * _state.FontSize / 1000f, 0);
                _state.TextMatrix = m.Multiply(_state.TextMatrix);
            }
        }
    }

    private void Op_Tc(Operator op) { if (op.Operands.Count > 0) _state.CharSpacing = ToFloat(op.Operands[0]); }
    private void Op_Tw(Operator op) { if (op.Operands.Count > 0) _state.WordSpacing = ToFloat(op.Operands[0]); }
    private void Op_Tz(Operator op) { if (op.Operands.Count > 0) _state.HorizontalScaling = ToFloat(op.Operands[0]); }
    private void Op_TL(Operator op) { if (op.Operands.Count > 0) _state.Leading = ToFloat(op.Operands[0]); }
    private void Op_Ts(Operator op) { if (op.Operands.Count > 0) _state.TextRise = ToFloat(op.Operands[0]); }
    private void Op_Tr(Operator op) { if (op.Operands.Count > 0) _state.TextRenderMode = (Int32)ToFloat(op.Operands[0]); }
    private void Op_Tick() { Op_Tstar(); DrawText("\n"); }
    #endregion

    #region 操作符实现 - 路径
    private void Op_m(Operator op)
    {
        if (op.Operands.Count < 2) return;
        var x = ToFloat(op.Operands[0]);
        var y = _state.ToDeviceY(ToFloat(op.Operands[1]));
        _state.CurrentPath ??= new ImagePath();
        _state.CurrentPath.MoveTo(x, y);
    }

    private void Op_l(Operator op)
    {
        if (op.Operands.Count < 2) return;
        var x = ToFloat(op.Operands[0]);
        var y = _state.ToDeviceY(ToFloat(op.Operands[1]));
        _state.CurrentPath ??= new ImagePath();
        _state.CurrentPath.LineTo(x, y);
    }

    private void Op_re(Operator op)
    {
        if (op.Operands.Count < 4) return;
        var x = ToFloat(op.Operands[0]);
        var y = _state.ToDeviceY(ToFloat(op.Operands[1]));
        var w = ToFloat(op.Operands[2]);
        var h = ToFloat(op.Operands[3]);
        _state.CurrentPath ??= new ImagePath();
        _state.CurrentPath.AddRectangle(x, y - h, w, h);
    }

    private void Op_h() { _state.CurrentPath?.Close(); }
    private void Op_S() { StrokePath(); }
    private void Op_s() { _state.CurrentPath?.Close(); StrokePath(); }
    private void Op_f() { FillPath(); }
    private void Op_B() { FillPath(); StrokePath(); }
    private void Op_b() { _state.CurrentPath?.Close(); FillPath(); StrokePath(); }
    private void Op_n() { _state.CurrentPath = null; }
    #endregion

    #region 绘制辅助
    private RenderPaint BuildPaint(Boolean stroke)
    {
        var paint = new RenderPaint
        {
            Color = stroke ? _state.StrokeColor : _state.FillColor,
            Style = stroke ? RenderPaintStyle.Stroke : RenderPaintStyle.Fill,
            AntiAlias = true,
        };

        if (stroke)
        {
            paint.StrokeWidth = _state.LineWidth;
            paint.StrokeCap = _state.LineCap;
            paint.StrokeJoin = _state.LineJoin;
            paint.MiterLimit = _state.MiterLimit;
            paint.DashArray = _state.DashPattern;
            paint.DashPhase = _state.DashPhase;
        }

        return paint;
    }

    private void DrawText(String text)
    {
        if (String.IsNullOrEmpty(_state.FontKey)) return;

        var font = _fontMapper.GetFont(_state.FontKey!, _state.FontKey, _state.FontSize, text);
        var (x, y) = _state.GetTextPosition();
        var paint = new RenderPaint { Color = _state.FillColor, AntiAlias = true };

        _canvas.DrawText(text, x, y, font, paint);

        var advance = _canvas.MeasureText(text, font) + _state.CharSpacing * _state.FontSize / 1000f;
        var m = ImageMatrix.CreateTranslation(advance, 0);
        _state.TextMatrix = m.Multiply(_state.TextMatrix);
    }

    private void StrokePath()
    {
        var path = _state.CurrentPath;
        if (path == null) return;

        _canvas.DrawPath(path, BuildPaint(true));
        _state.CurrentPath = null;
    }

    private void FillPath()
    {
        var path = _state.CurrentPath;
        if (path == null) return;

        _canvas.FillPath(path, BuildPaint(false));
    }
    #endregion

    #region 工具方法
    private static Single ToFloat(Object value) => value switch
    {
        Single f => f, Double d => (Single)d, Int32 i => i, Int64 l => l,
        String s => Single.TryParse(s, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var r) ? r : 0,
        _ => 0f,
    };

    private static Byte ToByte(Object value) { var f = ToFloat(value); var clamped = f * (f <= 1 ? 255 : 1); if (clamped < 0) clamped = 0; if (clamped > 255) clamped = 255; return (Byte)clamped; }

    private static String GetStringValue(Object value)
    {
        if (value is String s) return s;
        if (value is PdfTextOperand operand) return operand.Value;
        return value.ToString() ?? String.Empty;
    }
    #endregion
}
