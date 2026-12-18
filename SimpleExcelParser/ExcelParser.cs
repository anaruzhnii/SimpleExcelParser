using System.Diagnostics;
using System.Globalization;
using System.Linq.Expressions;
using System.Numerics;
using System.Reflection;
using SimpleExcelParser.Attributes;
using SimpleExcelParser.Extensions;
using SimpleExcelParser.Xlsx;

namespace SimpleExcelParser;

public static class ExcelParser
{
	private static readonly HashSet<string> BoolTrueValues = new(StringComparer.OrdinalIgnoreCase)
	{
		"y",
		"yes",
		"1"
	};

	public static IEnumerable<TData> Parse<TData>(
		string filePath,
		string sheetName,
		IFormatProvider? formatProvider = null)
		where TData : new()
	{
		using var stream = File.OpenRead(filePath);

		foreach (var row in Parse<TData>(stream, sheetName, formatProvider))
		{
			yield return row;
		}
	}

	// The stream is left open.
	public static IEnumerable<TData> Parse<TData>(
		Stream stream,
		string sheetName,
		IFormatProvider? formatProvider = null)
		where TData : new()
	{
		formatProvider ??= CultureInfo.InvariantCulture;

		using var xlsx = new XlsxFile(stream);
		using var sheet = xlsx.OpenSheet(sheetName);

		var fieldOfColumn = MapHeader<TData>(sheet);

		while (sheet.NextRow())
		{
			if (TryParseRow(sheet, fieldOfColumn, formatProvider, out TData row))
			{
				yield return row;
			}
		}
	}

	// The first row with values is the header. Returns, per sheet column, the index into Map<TData>.Fields or -1.
	private static int[] MapHeader<TData>(XlsxSheet sheet)
	{
		var fieldOfColumn = new int[16];
		fieldOfColumn.AsSpan().Fill(-1);

		var mapped = new bool[Map<TData>.Fields.Length];
		var headerFound = false;

		while (!headerFound && sheet.NextRow())
		{
			while (sheet.NextCell(out var column))
			{
				var cell = sheet.ReadValue();

				if (cell.Kind == CellKind.Empty)
				{
					continue;
				}

				headerFound = true;

				var header = cell.AsText(CultureInfo.InvariantCulture).PrepareString();

				if (header.Length == 0 || !Map<TData>.Index.TryGetValue(header, out var fieldIndex))
				{
					continue;
				}

				if (mapped[fieldIndex])
				{
					throw new ArgumentException($"Column \"{header}\" is present more than once");
				}

				mapped[fieldIndex] = true;

				if (column >= fieldOfColumn.Length)
				{
					var oldLength = fieldOfColumn.Length;
					Array.Resize(ref fieldOfColumn, Math.Max(column + 1, oldLength * 2));
					fieldOfColumn.AsSpan(oldLength).Fill(-1);
				}

				fieldOfColumn[column] = fieldIndex;
			}
		}

		if (!headerFound)
		{
			throw new Exception("The file is empty");
		}

		Debug.Assert(!mapped.Contains(false));

		return fieldOfColumn;
	}

	private static bool TryParseRow<TData>(XlsxSheet sheet, int[] fieldOfColumn, IFormatProvider formatProvider, out TData row)
		where TData : new()
	{
		var fields = Map<TData>.Fields;
		var hasData = false;
		row = default!;

		while (sheet.NextCell(out var column))
		{
			if ((uint)column >= (uint)fieldOfColumn.Length || fieldOfColumn[column] < 0)
			{
				continue;
			}

			var cell = sheet.ReadValue();

			if (cell.Kind == CellKind.Empty)
			{
				continue;
			}

			if (!hasData)
			{
				hasData = true;
				row = new TData();
			}

			var field = fields[fieldOfColumn[column]];

			if (cell.Text is { Length: 0 } && !field.IsString)
			{
				continue;
			}

			field.Set(ref row, cell, formatProvider);
		}

		return hasData;
	}

	private delegate void Setter<T>(ref T row, CellValue cell, IFormatProvider formatProvider);

	private readonly record struct Field<T>(bool IsString, Setter<T> Set);

	// Per-type cache: the mapped fields with a compiled setter each, built once on first use.
	private static class Map<TData>
	{
		public static readonly Field<TData>[] Fields;
		public static readonly Dictionary<string, int> Index = new();

		static Map()
		{
			var fields = new List<Field<TData>>();

			foreach (var field in typeof(TData).GetFields())
			{
				var rowName = field.GetCustomAttribute<ExcelRowNameAttribute>()?.ExcelRowName.PrepareString();

				if (!string.IsNullOrEmpty(rowName))
				{
					Index.Add(rowName, fields.Count);
					fields.Add(new Field<TData>(field.FieldType == typeof(string), CompileSetter<TData>(field)));
				}
			}

			Fields = [.. fields];
		}
	}

	private static Setter<TData> CompileSetter<TData>(FieldInfo field)
	{
		var row = Expression.Parameter(typeof(TData).MakeByRefType());
		var cell = Expression.Parameter(typeof(CellValue));
		var formatProvider = Expression.Parameter(typeof(IFormatProvider));

		var type = Nullable.GetUnderlyingType(field.FieldType) ?? field.FieldType;
		var value = Expression.Call(Converter(type), cell, formatProvider);

		return Expression.Lambda<Setter<TData>>(
			Expression.Assign(Expression.Field(row, field), Expression.Convert(value, field.FieldType)),
			row, cell, formatProvider).Compile();
	}

	// Finds ReadString/ReadBoolean/... by type name; everything else must be a number.
	private static MethodInfo Converter(Type type)
	{
		const BindingFlags Flags = BindingFlags.Static | BindingFlags.NonPublic;

		return typeof(ExcelParser).GetMethod("Read" + type.Name, Flags)
			?? (typeof(INumber<>).MakeGenericType(type).IsAssignableFrom(type)
				? typeof(ExcelParser).GetMethod(nameof(ReadNumber), Flags)!.MakeGenericMethod(type)
				: throw new ArgumentException($"Field type {type.Name} is not supported"));
	}

	internal static string ReadString(CellValue cell, IFormatProvider formatProvider) => cell.AsText(formatProvider);

	internal static T ReadNumber<T>(CellValue cell, IFormatProvider formatProvider) where T : INumber<T> => cell.Kind switch
	{
		CellKind.Text => T.Parse(cell.Text!, formatProvider),
		_ when IsWholeNumber<T>.Value && !double.IsInteger(cell.Number) =>
			throw new FormatException($"Value \"{cell.Number}\" is not a valid {typeof(T).Name}"),
		_ => T.CreateChecked(cell.Number)
	};

	// Goes through the shortest round-trip text of the double: a direct conversion keeps double noise (31.1 -> 31.10000000000000142).
	internal static decimal ReadDecimal(CellValue cell, IFormatProvider formatProvider)
	{
		if (cell.Kind == CellKind.Text)
		{
			return decimal.Parse(cell.Text!, formatProvider);
		}

		Span<char> text = stackalloc char[32];
		cell.Number.TryFormat(text, out var length, default, formatProvider);

		return decimal.Parse(text[..length], NumberStyles.Float, formatProvider);
	}

	// True for integer types: 0.5 truncates to zero.
	private static class IsWholeNumber<T> where T : INumber<T>
	{
		public static readonly bool Value = T.CreateTruncating(0.5) == T.Zero;
	}

	internal static bool ReadBoolean(CellValue cell, IFormatProvider formatProvider) => cell.Kind switch
	{
		CellKind.Boolean => cell.Number != 0,
		CellKind.Number => cell.Number == 1,
		_ => BoolTrueValues.Contains(cell.Text!)
	};

	internal static char ReadChar(CellValue cell, IFormatProvider formatProvider) => cell.AsText(formatProvider)[0];

	internal static DateTime ReadDateTime(CellValue cell, IFormatProvider formatProvider)
	{
		if (cell.Kind != CellKind.Text)
		{
			return DateTime.FromOADate(cell.Number);
		}

		var s = cell.Text!;

		if (DateTime.TryParse(s, formatProvider, DateTimeStyles.None, out var parsed))
		{
			return parsed;
		}

		if (double.TryParse(s, formatProvider, out var oaDate))
		{
			return DateTime.FromOADate(oaDate);
		}

		throw new FormatException($"Value \"{s}\" is not recognized as a valid datetime");
	}

	internal static DateOnly ReadDateOnly(CellValue cell, IFormatProvider formatProvider) =>
		DateOnly.FromDateTime(ReadDateTime(cell, formatProvider));

	internal static TimeOnly ReadTimeOnly(CellValue cell, IFormatProvider formatProvider) => cell.Kind == CellKind.Text
		? TimeOnly.Parse(LastToken(cell.Text!), formatProvider)
		: TimeOnly.FromDateTime(DateTime.FromOADate(cell.Number));

	internal static TimeSpan ReadTimeSpan(CellValue cell, IFormatProvider formatProvider) => cell.Kind == CellKind.Text
		? TimeSpan.Parse(LastToken(cell.Text!), formatProvider)
		: DateTime.FromOADate(cell.Number).TimeOfDay;

	// "12/30/1899 11:16:00" -> "11:16:00"
	private static ReadOnlySpan<char> LastToken(string s) => s.AsSpan(s.LastIndexOf(' ') + 1);
}
