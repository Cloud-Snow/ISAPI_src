using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.CreateRefreshJobResult", ServerTypeId = "{b020a172-1e1c-4327-a356-6002d815e3ea}")]
public sealed class CreateRefreshJobResult : ClientObject
{
	[Remote]
	public bool CreatedJob
	{
		get
		{
			CheckUninitializedProperty("CreatedJob");
			return (bool)base.ObjectData.Properties["CreatedJob"];
		}
		set
		{
			base.ObjectData.Properties["CreatedJob"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CreatedJob", value));
			}
		}
	}

	[Remote]
	public int CurrentJobId
	{
		get
		{
			CheckUninitializedProperty("CurrentJobId");
			return (int)base.ObjectData.Properties["CurrentJobId"];
		}
		set
		{
			base.ObjectData.Properties["CurrentJobId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CurrentJobId", value));
			}
		}
	}

	[Remote]
	public bool EncounteredError
	{
		get
		{
			CheckUninitializedProperty("EncounteredError");
			return (bool)base.ObjectData.Properties["EncounteredError"];
		}
		set
		{
			base.ObjectData.Properties["EncounteredError"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EncounteredError", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public CreateRefreshJobResult(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "CreatedJob":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CreatedJob"] = reader.ReadBoolean();
			break;
		case "CurrentJobId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CurrentJobId"] = reader.ReadInt32();
			break;
		case "EncounteredError":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EncounteredError"] = reader.ReadBoolean();
			break;
		}
		return flag;
	}
}
