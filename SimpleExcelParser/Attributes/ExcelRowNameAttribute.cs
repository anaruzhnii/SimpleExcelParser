namespace SimpleExcelParser.Attributes;

[AttributeUsage(AttributeTargets.Field)]
public sealed class ExcelRowNameAttribute(string name) : Attribute
{
	public string ExcelRowName { get; } = name;
}
