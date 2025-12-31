using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.App", ServerTypeId = "{7b3e0c67-45c1-423c-af60-240bd774adc0}")]
public sealed class App : ClientObject
{
	[Remote]
	public string AssetId
	{
		get
		{
			CheckUninitializedProperty("AssetId");
			return (string)base.ObjectData.Properties["AssetId"];
		}
	}

	[Remote]
	public string ContentMarket
	{
		get
		{
			CheckUninitializedProperty("ContentMarket");
			return (string)base.ObjectData.Properties["ContentMarket"];
		}
	}

	[Remote]
	public string VersionString
	{
		get
		{
			CheckUninitializedProperty("VersionString");
			return (string)base.ObjectData.Properties["VersionString"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public App(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AssetId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AssetId"] = reader.ReadString();
			break;
		case "ContentMarket":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ContentMarket"] = reader.ReadString();
			break;
		case "VersionString":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["VersionString"] = reader.ReadString();
			break;
		}
		return flag;
	}
}
