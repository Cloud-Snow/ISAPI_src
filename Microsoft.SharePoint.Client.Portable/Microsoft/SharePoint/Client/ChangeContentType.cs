using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.ChangeContentType", ServerTypeId = "{b50ef7a3-7f78-4afc-91ef-616591de9e4d}")]
public sealed class ChangeContentType : Change
{
	[Remote]
	public ContentTypeId ContentTypeId
	{
		get
		{
			CheckUninitializedProperty("ContentTypeId");
			return (ContentTypeId)base.ObjectData.Properties["ContentTypeId"];
		}
	}

	[Remote]
	public Guid WebId
	{
		get
		{
			CheckUninitializedProperty("WebId");
			return (Guid)base.ObjectData.Properties["WebId"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ChangeContentType(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ContentTypeId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ContentTypeId"] = reader.Read<ContentTypeId>();
			break;
		case "WebId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WebId"] = reader.ReadGuid();
			break;
		}
		return flag;
	}
}
