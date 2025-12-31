using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.AlternateUrl", ServerTypeId = "{19e49ab8-90d1-44e1-b186-face114707f5}")]
public class AlternateUrl : ClientObject
{
	[Remote]
	public string Uri
	{
		get
		{
			CheckUninitializedProperty("Uri");
			return (string)base.ObjectData.Properties["Uri"];
		}
	}

	[Remote]
	public UrlZone UrlZone
	{
		get
		{
			CheckUninitializedProperty("UrlZone");
			return (UrlZone)base.ObjectData.Properties["UrlZone"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public AlternateUrl(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Uri":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Uri"] = reader.ReadString();
			break;
		case "UrlZone":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UrlZone"] = reader.ReadEnum<UrlZone>();
			break;
		}
		return flag;
	}
}
