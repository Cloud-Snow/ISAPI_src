using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.TenantAppInstance", ServerTypeId = "{729f09b7-a266-4d40-8689-0a1490156244}")]
public sealed class TenantAppInstance : ClientObject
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
	public Guid SiteId
	{
		get
		{
			CheckUninitializedProperty("SiteId");
			return (Guid)base.ObjectData.Properties["SiteId"];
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
	public TenantAppInstance(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "SiteId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SiteId"] = reader.ReadGuid();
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
