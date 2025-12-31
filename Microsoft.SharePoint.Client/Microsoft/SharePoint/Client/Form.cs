using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.Form", ServerTypeId = "{50aaca3c-fa54-47d2-b946-a2839ee956a9}")]
public class Form : ClientObject
{
	[Remote]
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public string ServerRelativeUrl
	{
		get
		{
			CheckUninitializedProperty("ServerRelativeUrl");
			return (string)base.ObjectData.Properties["ServerRelativeUrl"];
		}
	}

	[Remote]
	public PageType FormType
	{
		get
		{
			CheckUninitializedProperty("FormType");
			return (PageType)base.ObjectData.Properties["FormType"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Form(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "ServerRelativeUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ServerRelativeUrl"] = reader.ReadString();
			break;
		case "FormType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FormType"] = reader.ReadEnum<PageType>();
			break;
		}
		return flag;
	}
}
