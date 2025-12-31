using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Publishing;

[ScriptType("SP.Publishing.VariationLabel", ServerTypeId = "{fd2e4d24-40a9-4e14-9233-05afe7bca149}")]
public sealed class VariationLabel : ClientObject
{
	[Remote]
	public string DisplayName
	{
		get
		{
			CheckUninitializedProperty("DisplayName");
			return (string)base.ObjectData.Properties["DisplayName"];
		}
	}

	[Remote]
	public bool IsSource
	{
		get
		{
			CheckUninitializedProperty("IsSource");
			return (bool)base.ObjectData.Properties["IsSource"];
		}
	}

	[Remote]
	public string Language
	{
		get
		{
			CheckUninitializedProperty("Language");
			return (string)base.ObjectData.Properties["Language"];
		}
	}

	[Remote]
	public string Locale
	{
		get
		{
			CheckUninitializedProperty("Locale");
			return (string)base.ObjectData.Properties["Locale"];
		}
	}

	[Remote]
	public string Title
	{
		get
		{
			CheckUninitializedProperty("Title");
			return (string)base.ObjectData.Properties["Title"];
		}
	}

	[Remote]
	public string TopWebUrl
	{
		get
		{
			CheckUninitializedProperty("TopWebUrl");
			return (string)base.ObjectData.Properties["TopWebUrl"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public VariationLabel(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		switch (peekedName)
		{
		case "DisplayName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DisplayName"] = reader.ReadString();
			break;
		case "IsSource":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsSource"] = reader.ReadBoolean();
			break;
		case "Language":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Language"] = reader.ReadString();
			break;
		case "Locale":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Locale"] = reader.ReadString();
			break;
		case "Title":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Title"] = reader.ReadString();
			break;
		case "TopWebUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TopWebUrl"] = reader.ReadString();
			break;
		}
		return flag;
	}
}
