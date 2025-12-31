using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.Packaging;

[ScriptType("Microsoft.SharePoint.Packaging.AppDetails", ServerTypeId = "{393dbb05-a6c5-4159-83a7-dd70055ad640}")]
public sealed class AppDetails : ClientObject
{
	[Remote]
	public string EulaUrl
	{
		get
		{
			CheckUninitializedProperty("EulaUrl");
			return (string)base.ObjectData.Properties["EulaUrl"];
		}
	}

	[Remote]
	public string PrivacyUrl
	{
		get
		{
			CheckUninitializedProperty("PrivacyUrl");
			return (string)base.ObjectData.Properties["PrivacyUrl"];
		}
	}

	[Remote]
	public string Publisher
	{
		get
		{
			CheckUninitializedProperty("Publisher");
			return (string)base.ObjectData.Properties["Publisher"];
		}
	}

	[Remote]
	public string ShortDescription
	{
		get
		{
			CheckUninitializedProperty("ShortDescription");
			return (string)base.ObjectData.Properties["ShortDescription"];
		}
	}

	[Remote]
	public string SupportUrl
	{
		get
		{
			CheckUninitializedProperty("SupportUrl");
			return (string)base.ObjectData.Properties["SupportUrl"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public AppDetails(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "EulaUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EulaUrl"] = reader.ReadString();
			break;
		case "PrivacyUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PrivacyUrl"] = reader.ReadString();
			break;
		case "Publisher":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Publisher"] = reader.ReadString();
			break;
		case "ShortDescription":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ShortDescription"] = reader.ReadString();
			break;
		case "SupportUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SupportUrl"] = reader.ReadString();
			break;
		}
		return flag;
	}
}
