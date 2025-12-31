using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Utilities;

[ScriptType("SP.Utilities.WopiProperties", ServerTypeId = "{690c6ecd-195f-4ed8-b282-04dfda883845}")]
public class WopiProperties : ClientObject
{
	[Remote]
	public string AccessToken
	{
		get
		{
			CheckUninitializedProperty("AccessToken");
			return (string)base.ObjectData.Properties["AccessToken"];
		}
	}

	[Remote]
	public long AccessTokenTtl
	{
		get
		{
			CheckUninitializedProperty("AccessTokenTtl");
			return (long)base.ObjectData.Properties["AccessTokenTtl"];
		}
	}

	[Remote]
	public string AppIconUrl
	{
		get
		{
			CheckUninitializedProperty("AppIconUrl");
			return (string)base.ObjectData.Properties["AppIconUrl"];
		}
	}

	[Remote]
	public string ErrorMessageToDisplay
	{
		get
		{
			CheckUninitializedProperty("ErrorMessageToDisplay");
			return (string)base.ObjectData.Properties["ErrorMessageToDisplay"];
		}
	}

	[Remote]
	public string RedirectUrl
	{
		get
		{
			CheckUninitializedProperty("RedirectUrl");
			return (string)base.ObjectData.Properties["RedirectUrl"];
		}
	}

	[Remote]
	public string WebApplicationUrl
	{
		get
		{
			CheckUninitializedProperty("WebApplicationUrl");
			return (string)base.ObjectData.Properties["WebApplicationUrl"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public WopiProperties(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AccessToken":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AccessToken"] = reader.ReadString();
			break;
		case "AccessTokenTtl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AccessTokenTtl"] = reader.ReadInt64();
			break;
		case "AppIconUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AppIconUrl"] = reader.ReadString();
			break;
		case "ErrorMessageToDisplay":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ErrorMessageToDisplay"] = reader.ReadString();
			break;
		case "RedirectUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RedirectUrl"] = reader.ReadString();
			break;
		case "WebApplicationUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WebApplicationUrl"] = reader.ReadString();
			break;
		}
		return flag;
	}
}
