using System.IO.Compression;
using System.Text;

namespace SimpleExcelParser.Xlsx;

// shortcut: the workbook is assumed to live at xl/workbook.xml (true for Excel and the common writers), upgrade by reading _rels/.rels.
internal sealed class XlsxFile : IDisposable
{
	private readonly ZipArchive archive;

	public XlsxFile(Stream stream) => archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);

	public void Dispose() => archive.Dispose();

	public XlsxSheet OpenSheet(string sheetName)
	{
		var target = FindSheetPath(FindSheetRelationshipId(sheetName));
		var sharedStrings = ReadSharedStrings();

		return new XlsxSheet(Open(target), sharedStrings);
	}

	private XmlScanner Open(string path) => new((archive.GetEntry(path) ?? throw new InvalidDataException($"{path} is missing in the workbook")).Open());

	private string FindSheetRelationshipId(string sheetName)
	{
		using var xml = Open("xl/workbook.xml");

		while (xml.NextTag(out var tag))
		{
			if (tag.IsClosing)
			{
				continue;
			}

			var name = tag.Name;

			if (name.SequenceEqual("workbookPr"u8)
				&& tag.TryGetAttribute("date1904"u8, out var date1904)
				&& (date1904.SequenceEqual("1"u8) || date1904.SequenceEqual("true"u8)))
			{
				throw new NotSupportedException("The 1904 date system is not supported");
			}

			if (name.SequenceEqual("sheet"u8)
				&& tag.TryGetAttribute("name"u8, out var sheet)
				&& XmlText.Decode(sheet) == sheetName
				&& tag.TryGetAttribute("id"u8, out var id))
			{
				return Encoding.UTF8.GetString(id);
			}
		}

		throw new Exception($"Sheet {sheetName} is not found");
	}

	private string FindSheetPath(string relationshipId)
	{
		using var xml = Open("xl/_rels/workbook.xml.rels");

		while (xml.NextTag(out var tag))
		{
			if (!tag.IsClosing
				&& tag.Name.SequenceEqual("Relationship"u8)
				&& tag.TryGetAttribute("Id"u8, out var id)
				&& Encoding.UTF8.GetString(id) == relationshipId
				&& tag.TryGetAttribute("Target"u8, out var target))
			{
				var path = XmlText.Decode(target);

				return path.StartsWith('/') ? path[1..] : "xl/" + path;
			}
		}

		throw new InvalidDataException($"Relationship {relationshipId} is missing in the workbook");
	}

	private List<string> ReadSharedStrings()
	{
		var strings = new List<string>();
		var entry = archive.GetEntry("xl/sharedStrings.xml");

		if (entry is null)
		{
			return strings;
		}

		using var xml = new XmlScanner(entry.Open());
		string? current = null;

		while (xml.NextTag(out var tag))
		{
			var name = tag.Name;
			var isSi = name.SequenceEqual("si"u8);

			if (isSi && tag.IsClosing)
			{
				strings.Add(current ?? string.Empty);
				current = null;
			}
			else if (isSi && tag.IsSelfClosing)
			{
				strings.Add(string.Empty);
			}
			else if (!tag.IsClosing && !tag.IsSelfClosing && name.SequenceEqual("t"u8))
			{
				// Rich text is several runs, each in its own <t>.
				var run = XmlText.Decode(xml.ReadText());
				current = current is null ? run : current + run;
			}
			else if (!tag.IsClosing && name.SequenceEqual("rPh"u8))
			{
				xml.SkipUntilClosing("rPh"u8);
			}
		}

		return strings;
	}
}
