namespace SimpleExcelParser.Extensions;

internal static class StringExtensions
{
	public static string PrepareString(this string? s)
	{
		if (string.IsNullOrWhiteSpace(s))
		{
			return string.Empty;
		}

		var trimmed = s.AsSpan().Trim();
		Span<char> buffer = trimmed.Length <= 256 ? stackalloc char[256] : new char[trimmed.Length];
		var length = 0;

		foreach (var c in trimmed)
		{
			if (c is not (' ' or '\\' or '/' or '_'))
			{
				buffer[length++] = char.ToLowerInvariant(c);
			}
		}

		return new string(buffer[..length]);
	}
}
