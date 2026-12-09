using System.IO.Compression;

namespace NewLife.Office.Pdf;

/// <summary>PDF 页内容流定位器</summary>
/// <remarks>
/// <see cref="PdfContentStream(Byte[])"/> 只负责解析内容流字节，不了解页面结构；
/// 本类按 xref 与页对象字典取出指定页的有效内容流（已按 Filter 解压），供渲染管线按页解析操作符。
/// </remarks>
public static class PdfPageContentLocator
{
    /// <summary>取得指定页面的内容流字节</summary>
    /// <param name="pdfBytes">完整 PDF 文件字节</param>
    /// <param name="pageIndex">页面索引（0 起）</param>
    /// <returns>解压后的内容流字节；页面不存在时返回 null</returns>
    public static Byte[]? GetPageContent(Byte[] pdfBytes, Int32 pageIndex)
    {
        if (pdfBytes == null) return null;
        if (pageIndex < 0) return null;

        var xref = new PdfXRefTable(pdfBytes);
        var pageObjNum = GetPageObjectNumber(pdfBytes, pageIndex);
        if (pageObjNum <= 0) return null;

        var pageObj = PdfObjectParser.ReadObject(pdfBytes, xref, pageObjNum);
        if (pageObj is not DictObj pageDict) return null;

        if (!pageDict.Value.TryGetValue("Contents", out var contents)) return null;

        if (contents is Ref contentsRef) return GetStreamData(pdfBytes, xref, contentsRef.ObjNum);

        if (contents is PdfArray array)
        {
            using var ms = new MemoryStream();
            foreach (var item in array.Items)
            {
                if (item is not Ref itemRef) continue;

                var data = GetStreamData(pdfBytes, xref, itemRef.ObjNum);
                if (data != null) ms.Write(data, 0, data.Length);
            }

            return ms.Length > 0 ? ms.ToArray() : null;
        }

        return null;
    }

    /// <summary>取得指定页的对象号</summary>
    /// <param name="pdfBytes">完整 PDF 文件字节</param>
    /// <param name="pageIndex">页面索引（0 起）</param>
    /// <returns>页对象号；不存在时返回 0</returns>
    public static Int32 GetPageObjectNumber(Byte[] pdfBytes, Int32 pageIndex)
    {
        if (pdfBytes == null || pageIndex < 0) return 0;

        var numbers = GetPageObjectNumbers(pdfBytes);
        return pageIndex < numbers.Count ? numbers[pageIndex] : 0;
    }

    /// <summary>按文件顺序列出所有页对象号</summary>
    /// <param name="pdfBytes">完整 PDF 文件字节</param>
    /// <returns>页对象号列表</returns>
    public static List<Int32> GetPageObjectNumbers(Byte[] pdfBytes)
    {
        var result = new List<Int32>();
        if (pdfBytes == null) return result;

        var text = System.Text.Encoding.GetEncoding(28591).GetString(pdfBytes);
        var pos = 0;
        while (true)
        {
            var found = text.IndexOf("/Type", pos, StringComparison.Ordinal);
            if (found < 0) break;

            var afterType = found + 5;
            while (afterType < text.Length && Char.IsWhiteSpace(text[afterType])) afterType++;

            if (afterType < text.Length && text[afterType] == '/')
            {
                var typeStart = afterType + 1;
                var typeEnd = typeStart;
                while (typeEnd < text.Length && (Char.IsLetter(text[typeEnd]) || text[typeEnd] == '_')) typeEnd++;

                if (text[typeStart..typeEnd] == "Page" && TryGetObjectNumber(text, found, out var num) && !result.Contains(num))
                    result.Add(num);
            }

            pos = found + 5;
        }

        return result;
    }

    /// <summary>从 /Type 位置回溯对象号</summary>
    private static Boolean TryGetObjectNumber(String text, Int32 typeIndex, out Int32 objNum)
    {
        objNum = 0;

        var objStart = text.LastIndexOf("obj", typeIndex, StringComparison.Ordinal);
        if (objStart < 0) return false;

        // 对象定义形如 "3 0 obj"：跳过代数号与空白后取对象号
        var numEnd = objStart - 1;
        while (numEnd >= 0 && Char.IsWhiteSpace(text[numEnd])) numEnd--;
        while (numEnd >= 0 && Char.IsDigit(text[numEnd])) numEnd--;
        while (numEnd >= 0 && Char.IsWhiteSpace(text[numEnd])) numEnd--;

        var numStart = numEnd;
        while (numStart >= 0 && Char.IsDigit(text[numStart])) numStart--;
        numStart++;

        if (numEnd < numStart) return false;

        return Int32.TryParse(text[numStart..(numEnd + 1)], out objNum);
    }

    private static Byte[]? GetStreamData(Byte[] pdfBytes, PdfXRefTable xref, Int32 objNum)
    {
        var obj = PdfObjectParser.ReadObject(pdfBytes, xref, objNum);
        if (obj is not PdfStream stream) return null;

        return Decompress(stream.Data, stream.Dict) ?? stream.Data;
    }

    private static Byte[]? Decompress(Byte[] raw, PdfDict? dict)
    {
        if (dict == null || !dict.TryGetValue("Filter", out var filter)) return raw;

        var name = filter switch
        {
            PdfName n => n.Value,
            PdfString s => s.Value,
            _ => null,
        };
        if (name is not ("FlateDecode" or "Fl")) return raw;

        try
        {
            using var input = new MemoryStream(raw);
            // 跳过 2 字节 zlib 头，再用 Deflate 解压，兼容 net45/netstandard
            input.ReadByte();
            input.ReadByte();
            using var inflate = new DeflateStream(input, CompressionMode.Decompress);
            using var output = new MemoryStream();
            inflate.CopyTo(output);
            return output.ToArray();
        }
        catch
        {
            return raw;
        }
    }
}
