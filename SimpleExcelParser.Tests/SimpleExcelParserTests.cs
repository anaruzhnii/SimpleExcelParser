using System.Globalization;
using System.IO.Compression;
using FluentAssertions;
using SimpleExcelParser.Attributes;
using SimpleExcelParser.TestBase;
using SimpleExcelParser.Xlsx;

namespace SimpleExcelParser.Tests;

public class SimpleExcelParserTests
{
	private readonly string testDataFilePath = "test-data.xlsx";

	[Fact]
	public void ExcelParserTest()
	{
		var rowsFromFile = ExcelParser.Parse<TestDataRow>(testDataFilePath, "Sheet1").ToArray();
		rowsFromFile.Length.Should().Be(122);

		rowsFromFile.Take(2).Should().ContainInOrder(ExpectedData);
	}

	[Fact]
	public void CellConversionsFromStringsAndFractions()
	{
		var p = CultureInfo.InvariantCulture;
		static CellValue Text(string s) => new(CellKind.Text, Text: s);
		static CellValue Number(double d) => new(CellKind.Number, d);

		ExcelParser.ReadNumber<int>(Text("13"), p).Should().Be(13);
		ExcelParser.ReadNumber<float>(Number(28.8), p).Should().Be(28.8f);
		ExcelParser.ReadDecimal(Number(31.1), p).Should().Be(31.1m);
		ExcelParser.ReadBoolean(Text("YES"), p).Should().BeTrue();
		ExcelParser.ReadBoolean(Text("no"), p).Should().BeFalse();
		ExcelParser.ReadDateTime(Text("2022-01-01 07:12:00"), p).Should().Be(new DateTime(2022, 1, 1, 7, 12, 0));
		ExcelParser.ReadTimeSpan(Text("12/30/1899 15:16:00"), p).Should().Be(new TimeSpan(15, 16, 0));
		Assert.Throws<FormatException>(() => ExcelParser.ReadNumber<int>(Number(13.5), p));
	}

	[Fact]
	public void XmlTextDecode()
	{
		XmlText.Decode("a &amp; b &lt;&#x41;&#66;&gt; _x000D_x_x005F_"u8).Should().Be("a & b <AB> \rx_");
		XmlText.Decode("plain_text &unknown; ü"u8).Should().Be("plain_text &unknown; ü");
	}

	// Covers what the Excel-written fixture does not: inline and rich strings, phonetic runs, entities in
	// the sheet name, self-closing rows and cells, cells without a reference, namespace prefixes and unmapped columns.
	[Fact]
	public void HandWrittenWorkbook()
	{
		const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

		var memory = new MemoryStream();

		using (var zip = new ZipArchive(memory, ZipArchiveMode.Create, leaveOpen: true))
		{
			void Add(string path, string xml)
			{
				using var writer = new StreamWriter(zip.CreateEntry(path).Open());
				writer.Write(xml);
			}

			Add("xl/workbook.xml", $"<?xml version=\"1.0\"?><workbook xmlns=\"{Main}\" xmlns:r=\"urn:r\"><sheets><sheet name='Other' sheetId='1' r:id='rId2'/><sheet name=\"Data &amp; More\" sheetId=\"2\" r:id=\"rId1\"/></sheets></workbook>");
			Add("xl/_rels/workbook.xml.rels", "<Relationships><Relationship Id=\"rId1\" Target=\"worksheets/s1.xml\"/><Relationship Id=\"rId2\" Target=\"/xl/worksheets/s2.xml\"/></Relationships>");
			Add("xl/sharedStrings.xml", $"<sst xmlns=\"{Main}\"><si><t>Qty</t></si><si><t xml:space=\"preserve\">x &amp; y</t><rPh><t>ignored</t></rPh></si></sst>");
			Add("xl/worksheets/s2.xml", "<worksheet/>");
			Add("xl/worksheets/s1.xml", $"""
				<x:worksheet xmlns:x="{Main}"><x:sheetData>
				<x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>Name</x:t></x:is></x:c><x:c r="B1" t="s"><x:v>0</x:v></x:c><x:c r="C1" t="str"><x:v>OK</x:v></x:c></x:row>
				<x:row r="2"><x:c r="A2" t="inlineStr"><x:is><x:r><x:t>Tom </x:t></x:r><x:r><x:t>&amp; Jerry</x:t></x:r></x:is></x:c><x:c r="B2"><x:v>3</x:v></x:c><x:c r="C2" t="b"><x:v>1</x:v></x:c><x:c r="D2"><x:v>9</x:v></x:c></x:row>
				<x:row r="3"/>
				<x:row r="4"><x:c t="s"><x:v>1</x:v></x:c><x:c><x:v>4</x:v></x:c><x:c r="C4" s="1"/></x:row>
				</x:sheetData></x:worksheet>
				""");
		}

		memory.Position = 0;

		var rows = ExcelParser.Parse<SmallRow>(memory, "Data & More").ToArray();

		rows.Select(r => (r.Name, r.Qty, r.Ok)).Should().Equal(("Tom & Jerry", 3, true), ("x & y", 4, false));
		Assert.Throws<Exception>(() => ExcelParser.Parse<SmallRow>(memory, "Missing").ToArray());
	}

	public class SmallRow
	{
		[ExcelRowName("Name")]
		public string? Name;

		[ExcelRowName("Qty")]
		public int Qty;

		[ExcelRowName("OK")]
		public bool Ok;
	}

	private static readonly TestDataRow[] ExpectedData = new TestDataRow[]
	{
		new TestDataRow
		{
			String = "str1",
			Bool = true,
			NullableBool = true,
			Byte = 1,
			NullableByte = 3,
			SByte = 4,
			NullableSByte = 6,
			Short = 7,
			NullableShort = 9,
			UShort = 10,
			NullableUShort = 12,
			Int = 13,
			NullableInt = 15,
			UInt = 16,
			NullableUInt = 18,
			Long = 19,
			NullableLong = 21,
			ULong = 22,
			NullableULong = 24,
			Char = 'a',
			NullableChar = 'c',
			Double = 25.5,
			NullableDouble = 27.7,
			Float = 28.8f,
			NullableFloat = 30.3f,
			Decimal = 31.1m,
			NullableDecimal = 33.3m,
			DateTime = new DateTime(2022, 01, 01, 07, 12, 00),
			NullableDateTime = new DateTime(2022, 01, 03, 07, 12, 00),
			DateOnly = new DateOnly(2022, 01, 01),
			NullableDateOnly = new DateOnly(2022, 01, 03),
			TimeOnly = new TimeOnly(11, 16, 00),
			NullableTimeOnly = new TimeOnly(13, 16, 00),
			TimeSpan = new TimeSpan(15, 16, 00),
			NullableTimeSpan = new TimeSpan(17, 16, 00)
		},
		new TestDataRow
		{
			String = "str2",
			Bool = false,
			NullableBool = null,
			Byte = 2,
			NullableByte = null,
			SByte = 5,
			NullableSByte = null,
			Short = 8,
			NullableShort = null,
			UShort = 11,
			NullableUShort = null,
			Int = 14,
			NullableInt = null,
			UInt = 17,
			NullableUInt = null,
			Long = 20,
			NullableLong = null,
			ULong = 23,
			NullableULong = null,
			Char = 'b',
			NullableChar = null,
			Double = 26.6,
			NullableDouble = null,
			Float = 29.9f,
			NullableFloat = null,
			Decimal = 32.2m,
			NullableDecimal = null,
			DateTime = new DateTime(2022, 01, 02, 07, 12, 00),
			NullableDateTime = null,
			DateOnly = new DateOnly(2022, 01, 02),
			NullableDateOnly = null,
			TimeOnly = new TimeOnly(12, 16, 00),
			NullableTimeOnly = null,
			TimeSpan = new TimeSpan(12, 16, 00),
			NullableTimeSpan = null
		},
	};
}