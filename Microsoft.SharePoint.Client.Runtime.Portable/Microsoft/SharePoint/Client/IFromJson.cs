namespace Microsoft.SharePoint.Client;

public interface IFromJson
{
	void FromJson(JsonReader reader);

	bool CustomFromJson(JsonReader reader);
}
