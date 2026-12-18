using System.Diagnostics;
using System.Globalization;
using System.Linq.Expressions;
using System.Numerics;
using System.Reflection;
using System.Text;
using ExcelDataReader;
using SimpleExcelParser.Attributes;
using SimpleExcelParser.Extensions;

namespace SimpleExcelParser;

public static class ExcelParser
{
	private static readonly HashSet<string> BoolTrueValues = new(StringComparer.OrdinalIgnoreCase)
	{
		"y",
		"yes",
		"1"
	};

	static ExcelParser() => Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

	public static IEnumerable<TData> Parse<TData>(
		string filePath,
		string sheetName,
		ExcelReaderConfiguration? excelReaderConfiguration = null,
		IFormatProvider? formatProvider = null)
		where TData : new()
	{
		using var stream = File.OpenRead(filePath);

		foreach (var row in Parse<TData>(stream, sheetName, excelReaderConfiguration, formatProvider))
		{
			yield return row;
		}
	}

	public static IEnumerable<TData> Parse<TData>(
		Stream stream,
		string sheetName,
		ExcelReaderConfiguration? excelReaderConfiguration = null,
		IFormatProvider? formatProvider = null)
		where TData : new()
	{
		formatProvider ??= CultureInfo.InvariantCulture;

		using var reader = ExcelReaderFactory.CreateReader(stream, excelReaderConfiguration);

		while (reader.Name != sheetName)
		{
			if (!reader.NextResult())
			{
				throw new Exception($"Sheet {sheetName} is not found");
			}
		}

		if (!reader.Read())
		{
			throw new Exception("The file is empty");
		}

		var columns = MapHeader<TData>(reader);

		while (reader.Read())
		{
			if (TryParseRow(reader, columns, formatProvider, out TData row))
			{
				yield return row;
			}
		}
	}

	// columns[i] is the sheet column of Map<TData>.Fields[i], or -1 when the sheet has no such header.
	private static int[] MapHeader<TData>(IExcelDataReader dataReader)
	{
		var columns = new int[Map<TData>.Fields.Length];
		Array.Fill(columns, -1);

		for (var columnIndex = 0; columnIndex < dataReader.FieldCount; columnIndex++)
		{
			var header = dataReader.GetString(columnIndex).PrepareString();

			if (header.Length > 0 && Map<TData>.Index.TryGetValue(header, out var fieldIndex))
			{
				if (columns[fieldIndex] >= 0)
				{
					throw new ArgumentException($"Column \"{header}\" is present more than once");
				}

				columns[fieldIndex] = columnIndex;
			}
		}

		Debug.Assert(!columns.Contains(-1));

		return columns;
	}

	private static bool TryParseRow<TData>(IExcelDataReader dataReader, int[] columns, IFormatProvider formatProvider, out TData row)
		where TData : new()
	{
		var fields = Map<TData>.Fields;
		var hasData = false;
		row = new TData();

		for (var i = 0; i < columns.Length; i++)
		{
			if (columns[i] < 0)
			{
				continue;
			}

			var cell = dataReader.GetValue(columns[i]);

			if (cell == null)
			{
				continue;
			}

			hasData = true;

			if (cell is string { Length: 0 } && !fields[i].IsString)
			{
				continue;
			}

			fields[i].Set(ref row, cell, formatProvider);
		}

		return hasData;
	}

	private delegate void Setter<T>(ref T row, object cell, IFormatProvider formatProvider);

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
		var cell = Expression.Parameter(typeof(object));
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

	internal static string ReadString(object cell, IFormatProvider formatProvider) =>
		cell as string ?? Convert.ToString(cell, formatProvider)!;

	internal static T ReadNumber<T>(object cell, IFormatProvider formatProvider) where T : INumber<T> => cell switch
	{
		T value => value,
		double d when IsWholeNumber<T>.Value && !double.IsInteger(d) =>
			throw new FormatException($"Value \"{d}\" is not a valid {typeof(T).Name}"),
		double d => T.CreateChecked(d),
		string s => T.Parse(s, formatProvider),
		_ => T.Parse(Convert.ToString(cell, formatProvider)!, formatProvider)
	};

	// Goes through the shortest round-trip text of the double: a direct conversion keeps double noise (31.1 -> 31.10000000000000142).
	internal static decimal ReadDecimal(object cell, IFormatProvider formatProvider) => cell switch
	{
		decimal m => m,
		double d => FromDouble(d, formatProvider),
		string s => decimal.Parse(s, formatProvider),
		_ => decimal.Parse(Convert.ToString(cell, formatProvider)!, formatProvider)
	};

	private static decimal FromDouble(double d, IFormatProvider formatProvider)
	{
		Span<char> text = stackalloc char[32];
		d.TryFormat(text, out var length, default, formatProvider);

		return decimal.Parse(text[..length], NumberStyles.Float, formatProvider);
	}

	// True for integer types: 0.5 truncates to zero.
	private static class IsWholeNumber<T> where T : INumber<T>
	{
		public static readonly bool Value = T.CreateTruncating(0.5) == T.Zero;
	}

	internal static bool ReadBoolean(object cell, IFormatProvider formatProvider) => cell switch
	{
		bool b => b,
		double d => d == 1,
		string s => BoolTrueValues.Contains(s),
		_ => BoolTrueValues.Contains(Convert.ToString(cell, formatProvider)!)
	};

	internal static char ReadChar(object cell, IFormatProvider formatProvider) => cell switch
	{
		char c => c,
		string s => s[0],
		_ => Convert.ToString(cell, formatProvider)![0]
	};

	internal static DateTime ReadDateTime(object cell, IFormatProvider formatProvider)
	{
		switch (cell)
		{
			case DateTime dateTime:
				return dateTime;
			case double oaDate:
				return DateTime.FromOADate(oaDate);
		}

		var s = Convert.ToString(cell, formatProvider)!;

		if (DateTime.TryParse(s, formatProvider, DateTimeStyles.None, out var parsed))
		{
			return parsed;
		}

		if (double.TryParse(s, formatProvider, out var oaDateFromString))
		{
			return DateTime.FromOADate(oaDateFromString);
		}

		throw new FormatException($"Value \"{s}\" is not recognized as a valid datetime");
	}

	internal static DateOnly ReadDateOnly(object cell, IFormatProvider formatProvider) =>
		DateOnly.FromDateTime(ReadDateTime(cell, formatProvider));

	internal static TimeOnly ReadTimeOnly(object cell, IFormatProvider formatProvider) => cell is DateTime dateTime
		? TimeOnly.FromDateTime(dateTime)
		: TimeOnly.Parse(LastToken(Convert.ToString(cell, formatProvider)!), formatProvider);

	internal static TimeSpan ReadTimeSpan(object cell, IFormatProvider formatProvider) => cell switch
	{
		TimeSpan t => t,
		DateTime dateTime => dateTime.TimeOfDay,
		_ => TimeSpan.Parse(LastToken(Convert.ToString(cell, formatProvider)!), formatProvider)
	};

	// "12/30/1899 11:16:00" -> "11:16:00"
	private static ReadOnlySpan<char> LastToken(string s) => s.AsSpan(s.LastIndexOf(' ') + 1);
}
