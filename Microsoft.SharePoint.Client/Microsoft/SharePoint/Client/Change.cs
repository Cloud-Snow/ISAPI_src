using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.Change", ServerTypeId = "{c717121b-f82f-4afb-a2b7-25f67522120f}")]
public class Change : ClientObject
{
	[Remote]
	public ChangeToken ChangeToken
	{
		get
		{
			CheckUninitializedProperty("ChangeToken");
			return (ChangeToken)base.ObjectData.Properties["ChangeToken"];
		}
	}

	[Remote]
	public ChangeType ChangeType
	{
		get
		{
			CheckUninitializedProperty("ChangeType");
			return (ChangeType)base.ObjectData.Properties["ChangeType"];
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
	public DateTime Time
	{
		get
		{
			CheckUninitializedProperty("Time");
			return (DateTime)base.ObjectData.Properties["Time"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Change(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ChangeToken":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ChangeToken"] = reader.Read<ChangeToken>();
			break;
		case "ChangeType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ChangeType"] = reader.ReadEnum<ChangeType>();
			break;
		case "SiteId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SiteId"] = reader.ReadGuid();
			break;
		case "Time":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Time"] = reader.ReadDateTime();
			break;
		}
		return flag;
	}
}
