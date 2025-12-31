using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.ExchangeUserSyncState", ServerTypeId = "{df02e325-1546-4e32-bede-704630d31669}")]
public sealed class ExchangeUserSyncState : ClientObject
{
	[Remote]
	public bool IsOptedIn
	{
		get
		{
			CheckUninitializedProperty("IsOptedIn");
			return (bool)base.ObjectData.Properties["IsOptedIn"];
		}
	}

	[Remote]
	public DateTime LastEndTime
	{
		get
		{
			CheckUninitializedProperty("LastEndTime");
			return (DateTime)base.ObjectData.Properties["LastEndTime"];
		}
	}

	[Remote]
	public ExchangeSyncResult LastSyncResult
	{
		get
		{
			CheckUninitializedProperty("LastSyncResult");
			return (ExchangeSyncResult)base.ObjectData.Properties["LastSyncResult"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ExchangeUserSyncState(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "IsOptedIn":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsOptedIn"] = reader.ReadBoolean();
			break;
		case "LastEndTime":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LastEndTime"] = reader.ReadDateTime();
			break;
		case "LastSyncResult":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LastSyncResult"] = reader.ReadEnum<ExchangeSyncResult>();
			break;
		}
		return flag;
	}
}
