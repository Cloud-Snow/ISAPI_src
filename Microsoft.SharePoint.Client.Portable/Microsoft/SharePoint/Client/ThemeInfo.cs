using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.ThemeInfo", ServerTypeId = "{1e0a65dd-0c5f-4d2c-ab41-a74312709124}")]
public class ThemeInfo : ClientObject
{
	[Remote]
	public string AccessibleDescription
	{
		get
		{
			CheckUninitializedProperty("AccessibleDescription");
			return (string)base.ObjectData.Properties["AccessibleDescription"];
		}
	}

	[Remote]
	public string ThemeBackgroundImageUri
	{
		get
		{
			CheckUninitializedProperty("ThemeBackgroundImageUri");
			return (string)base.ObjectData.Properties["ThemeBackgroundImageUri"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ThemeInfo(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AccessibleDescription":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AccessibleDescription"] = reader.ReadString();
			break;
		case "ThemeBackgroundImageUri":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ThemeBackgroundImageUri"] = reader.ReadString();
			break;
		}
		return flag;
	}

	[Remote]
	public ClientResult<string> GetThemeShadeByName(string name)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetThemeShadeByName", new object[1] { name });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<string> GetThemeFontByName(string name, uint lcid)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetThemeFontByName", new object[2] { name, lcid });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
