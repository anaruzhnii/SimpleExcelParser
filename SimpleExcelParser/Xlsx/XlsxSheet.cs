using System.Globalization;

namespace SimpleExcelParser.Xlsx;

internal enum CellKind : byte
{
	Empty,
	Number,
	Boolean,
	Text
}

// A cell as read from the sheet. Numbers stay unboxed; dates and times are plain OA-date numbers.
// shortcut: the cell style is not read, so the target field type decides what a number means (date fields read it as a date).
internal readonly record struct CellValue(CellKind Kind, double Number = 0, string? Text = null)
{
	public string AsText(IFormatProvider formatProvider) =>
		Text ?? (Kind == CellKind.Boolean ? (Number != 0 ? "TRUE" : "FALSE") : Number.ToString(formatProvider));
}

internal sealed class XlsxSheet(XmlScanner xml, List<string> sharedStrings) : IDisposable
{
	private enum CellType
	{
		Number,
		SharedString,
		Boolean,
		Text
	}

	private bool rowIsEmpty;
	private int nextColumn;
	private CellType cellType;
	private bool cellIsEmpty;

	public void Dispose() => xml.Dispose();

	public bool NextRow()
	{
		while (xml.NextTag(out var tag))
		{
			var name = tag.Name;

			if (name.SequenceEqual("sheetData"u8))
			{
				if (tag.IsClosing || tag.IsSelfClosing)
				{
					return false;
				}
			}
			else if (!tag.IsClosing && name.SequenceEqual("row"u8))
			{
				rowIsEmpty = tag.IsSelfClosing;
				nextColumn = 0;

				return true;
			}
		}

		return false;
	}

	// Cells that are not read with ReadValue are skipped by the next call.
	public bool NextCell(out int column)
	{
		column = 0;

		if (rowIsEmpty)
		{
			return false;
		}

		while (xml.NextTag(out var tag))
		{
			var name = tag.Name;

			if (tag.IsClosing)
			{
				if (name.SequenceEqual("row"u8))
				{
					return false;
				}
			}
			else if (name.SequenceEqual("c"u8))
			{
				column = tag.TryGetAttribute("r"u8, out var reference) ? ColumnIndex(reference) : nextColumn;
				nextColumn = column + 1;
				cellIsEmpty = tag.IsSelfClosing;
				cellType = tag.TryGetAttribute("t"u8, out var type) ? TypeOf(type) : CellType.Number;

				return true;
			}
		}

		return false;
	}

	public CellValue ReadValue()
	{
		if (cellIsEmpty)
		{
			return default;
		}

		var value = default(CellValue);
		string? inlineText = null;

		while (xml.NextTag(out var tag))
		{
			var name = tag.Name;

			if (tag.IsClosing)
			{
				if (name.SequenceEqual("c"u8))
				{
					break;
				}
			}
			else if (tag.IsSelfClosing)
			{
				continue;
			}
			else if (name.SequenceEqual("v"u8))
			{
				value = ParseValue(xml.ReadText());
			}
			else if (name.SequenceEqual("t"u8))
			{
				// Inline strings: <is><t>..</t></is>, or several <r><t> runs.
				var run = XmlText.Decode(xml.ReadText());
				inlineText = inlineText is null ? run : inlineText + run;
			}
			else if (name.SequenceEqual("rPh"u8))
			{
				xml.SkipUntilClosing("rPh"u8);
			}
		}

		return inlineText is null ? value : new CellValue(CellKind.Text, Text: inlineText);
	}

	private CellValue ParseValue(ReadOnlySpan<byte> text)
	{
		if (text.IsEmpty && cellType != CellType.Text)
		{
			return default;
		}

		return cellType switch
		{
			CellType.SharedString => new CellValue(CellKind.Text, Text: sharedStrings[int.Parse(text, CultureInfo.InvariantCulture)]),
			CellType.Boolean => new CellValue(CellKind.Boolean, text[0] == '1' ? 1 : 0),
			CellType.Text => new CellValue(CellKind.Text, Text: XmlText.Decode(text)),
			_ => new CellValue(CellKind.Number, double.Parse(text, NumberStyles.Float, CultureInfo.InvariantCulture))
		};
	}

	// t="s" shared string, "b" boolean, "n" or none a number; "str", "inlineStr", "e" and "d" all carry text.
	private static CellType TypeOf(ReadOnlySpan<byte> t) => t switch
	{
		[] or [(byte)'n'] => CellType.Number,
		[(byte)'s'] => CellType.SharedString,
		[(byte)'b'] => CellType.Boolean,
		_ => CellType.Text
	};

	// "AB12" -> 27 (zero based)
	private static int ColumnIndex(ReadOnlySpan<byte> reference)
	{
		var column = 0;

		foreach (var b in reference)
		{
			if (b is < (byte)'A' or > (byte)'Z')
			{
				break;
			}

			column = column * 26 + (b - 'A' + 1);
		}

		return column - 1;
	}
}
