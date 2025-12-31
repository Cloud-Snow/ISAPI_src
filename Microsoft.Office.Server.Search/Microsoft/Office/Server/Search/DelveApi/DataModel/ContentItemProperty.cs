namespace Microsoft.Office.Server.Search.DelveApi.DataModel;

internal sealed class ContentItemProperty
{
	public string Name { get; set; }

	public string Value { get; set; }

	public ContentItemProperty()
	{
	}

	public ContentItemProperty(string name, string value)
	{
		Name = name;
		Value = value;
	}
}
