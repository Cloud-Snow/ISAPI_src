using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.SPMigrationJobStatus", ServerTypeId = "{6f5420d8-0b1c-4212-9770-ad7a2e67b3c7}")]
public class SPMigrationJobStatus : ClientObject
{
	[Remote]
	public Guid JobId
	{
		get
		{
			CheckUninitializedProperty("JobId");
			return (Guid)base.ObjectData.Properties["JobId"];
		}
		set
		{
			base.ObjectData.Properties["JobId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "JobId", value));
			}
		}
	}

	[Remote]
	public MigrationJobState JobState
	{
		get
		{
			CheckUninitializedProperty("JobState");
			return (MigrationJobState)base.ObjectData.Properties["JobState"];
		}
		set
		{
			base.ObjectData.Properties["JobState"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "JobState", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SPMigrationJobStatus(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "JobId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["JobId"] = reader.ReadGuid();
			break;
		case "JobState":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["JobState"] = reader.ReadEnum<MigrationJobState>();
			break;
		}
		return flag;
	}
}
