namespace Microsoft.SharePoint.Client;

public interface IFromJson
{
	/// <param name="reader"></param>
	void FromJson(JsonReader reader);

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="reader"></param>
	bool CustomFromJson(JsonReader reader);
}
