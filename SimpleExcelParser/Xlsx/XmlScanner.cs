using System.Buffers;
using System.Globalization;
using System.Text;

namespace SimpleExcelParser.Xlsx;

// Forward-only tag scanner over UTF-8 XML, streaming through a pooled buffer.
// shortcut: no comments, CDATA or DOCTYPE (Excel never writes them), upgrade if a generator needs them.
internal sealed class XmlScanner(Stream stream) : IDisposable
{
	private byte[] buffer = ArrayPool<byte>.Shared.Rent(16 * 1024);
	private int start;
	private int end;
	private bool eof;

	public void Dispose()
	{
		stream.Dispose();
		ArrayPool<byte>.Shared.Return(buffer);
		buffer = [];
	}

	// Moves to the next tag, skipping any text before it. The tag is valid until the next scanner call.
	public bool NextTag(out Tag tag)
	{
		tag = default;

		var open = IndexOf((byte)'<', 0);

		if (open < 0)
		{
			return false;
		}

		start += open;

		var from = 1;
		byte quote = 0;

		while (true)
		{
			var span = buffer.AsSpan(start + from, end - start - from);
			var i = quote == 0 ? span.IndexOfAny((byte)'>', (byte)'"', (byte)'\'') : span.IndexOf(quote);

			if (i < 0)
			{
				from = end - start;

				if (!Fill())
				{
					throw new InvalidDataException("Unexpected end of XML");
				}

				continue;
			}

			from += i + 1;

			if (quote != 0)
			{
				quote = 0;
			}
			else if (span[i] == '>')
			{
				break;
			}
			else
			{
				quote = span[i];
			}
		}

		tag = new Tag(buffer.AsSpan(start + 1, from - 2));
		start += from;

		return true;
	}

	// The text up to the next tag, valid until the next scanner call.
	public ReadOnlySpan<byte> ReadText()
	{
		var length = IndexOf((byte)'<', 0);

		if (length < 0)
		{
			length = end - start;
		}

		var text = buffer.AsSpan(start, length);
		start += length;

		return text;
	}

	public void SkipUntilClosing(ReadOnlySpan<byte> name)
	{
		while (NextTag(out var tag))
		{
			if (tag.IsClosing && tag.Name.SequenceEqual(name))
			{
				return;
			}
		}
	}

	// Offsets are relative to `start`, which Fill keeps stable by moving the unread bytes to the front.
	private int IndexOf(byte value, int from)
	{
		while (true)
		{
			var i = buffer.AsSpan(start + from, end - start - from).IndexOf(value);

			if (i >= 0)
			{
				return from + i;
			}

			from = end - start;

			if (!Fill())
			{
				return -1;
			}
		}
	}

	private bool Fill()
	{
		if (eof)
		{
			return false;
		}

		if (start > 0)
		{
			buffer.AsSpan(start, end - start).CopyTo(buffer);
			end -= start;
			start = 0;
		}
		else if (end == buffer.Length)
		{
			var bigger = ArrayPool<byte>.Shared.Rent(buffer.Length * 2);
			buffer.AsSpan(0, end).CopyTo(bigger);
			ArrayPool<byte>.Shared.Return(buffer);
			buffer = bigger;
		}

		var read = stream.Read(buffer, end, buffer.Length - end);

		if (read == 0)
		{
			eof = true;
			return false;
		}

		end += read;

		return true;
	}
}

// The inside of a tag: "c r=\"A1\"", "/row" or "v/". Namespace prefixes are ignored.
internal readonly ref struct Tag
{
	private static ReadOnlySpan<byte> Whitespace => " \t\r\n"u8;

	private readonly ReadOnlySpan<byte> raw;

	public Tag(ReadOnlySpan<byte> raw) => this.raw = raw;

	public bool IsClosing => !raw.IsEmpty && raw[0] == '/';

	public bool IsSelfClosing => !raw.IsEmpty && raw[^1] == '/';

	public ReadOnlySpan<byte> Name
	{
		get
		{
			var name = IsClosing ? raw[1..] : raw;
			var length = name.IndexOfAny(" \t\r\n/"u8);

			if (length >= 0)
			{
				name = name[..length];
			}

			return name[(name.IndexOf((byte)':') + 1)..];
		}
	}

	public bool TryGetAttribute(ReadOnlySpan<byte> localName, out ReadOnlySpan<byte> value)
	{
		var rest = raw;

		while (true)
		{
			var equals = rest.IndexOf((byte)'=');

			if (equals < 0)
			{
				break;
			}

			var key = rest[..equals].TrimEnd(Whitespace);
			key = key[(key.LastIndexOfAny(Whitespace) + 1)..];
			key = key[(key.IndexOf((byte)':') + 1)..];

			rest = rest[(equals + 1)..].TrimStart(Whitespace);

			if (rest.IsEmpty || rest[0] is not ((byte)'"' or (byte)'\''))
			{
				break;
			}

			var close = rest[1..].IndexOf(rest[0]);

			if (close < 0)
			{
				break;
			}

			if (key.SequenceEqual(localName))
			{
				value = rest.Slice(1, close);
				return true;
			}

			rest = rest[(close + 2)..];
		}

		value = default;

		return false;
	}
}

internal static class XmlText
{
	// UTF-8 to string, resolving XML entities and Excel's _xHHHH_ escapes.
	public static string Decode(ReadOnlySpan<byte> utf8)
	{
		if (utf8.IndexOfAny((byte)'&', (byte)'_') < 0)
		{
			return Encoding.UTF8.GetString(utf8);
		}

		Span<char> chars = utf8.Length <= 256 ? stackalloc char[256] : new char[utf8.Length];
		var length = Encoding.UTF8.GetChars(utf8, chars);
		var written = 0;

		// In place: every escape is longer than the characters it produces.
		for (var read = 0; read < length;)
		{
			var rest = chars[read..length];

			if (rest[0] == '&' && TryDecodeEntity(rest, out var rune, out var used))
			{
				written += rune.EncodeToUtf16(chars[written..]);
				read += used;
			}
			else if (rest[0] == '_' && TryDecodeEscape(rest, out var c))
			{
				chars[written++] = c;
				read += 7;
			}
			else
			{
				chars[written++] = chars[read++];
			}
		}

		return new string(chars[..written]);
	}

	private static bool TryDecodeEntity(ReadOnlySpan<char> s, out Rune rune, out int used)
	{
		rune = default;
		used = s.IndexOf(';') + 1;

		if (used < 3)
		{
			return false;
		}

		var name = s[1..(used - 1)];

		switch (name)
		{
			case "amp": rune = new Rune('&'); return true;
			case "lt": rune = new Rune('<'); return true;
			case "gt": rune = new Rune('>'); return true;
			case "quot": rune = new Rune('"'); return true;
			case "apos": rune = new Rune('\''); return true;
		}

		if (name[0] != '#')
		{
			return false;
		}

		int codePoint;
		var digits = name[1..];
		var parsed = digits.Length > 0 && digits[0] == 'x'
			? int.TryParse(digits[1..], NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out codePoint)
			: int.TryParse(digits, NumberStyles.None, CultureInfo.InvariantCulture, out codePoint);

		return parsed && Rune.TryCreate(codePoint, out rune);
	}

	private static bool TryDecodeEscape(ReadOnlySpan<char> s, out char c)
	{
		if (s.Length >= 7 && s[1] == 'x' && s[6] == '_'
			&& ushort.TryParse(s.Slice(2, 4), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var code))
		{
			c = (char)code;
			return true;
		}

		c = default;

		return false;
	}
}
