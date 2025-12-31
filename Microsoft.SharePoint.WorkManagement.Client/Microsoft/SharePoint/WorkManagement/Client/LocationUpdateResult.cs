using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.LocationUpdateResult", ServerTypeId = "{4d0a3245-9b4f-4986-8b91-87f209fc8bc7}")]
public sealed class LocationUpdateResult : ClientObject
{
	[Remote]
	public uint ActiveAddedCount
	{
		get
		{
			CheckUninitializedProperty("ActiveAddedCount");
			return (uint)base.ObjectData.Properties["ActiveAddedCount"];
		}
		set
		{
			base.ObjectData.Properties["ActiveAddedCount"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ActiveAddedCount", value));
			}
		}
	}

	[Remote]
	public uint AddedCount
	{
		get
		{
			CheckUninitializedProperty("AddedCount");
			return (uint)base.ObjectData.Properties["AddedCount"];
		}
		set
		{
			base.ObjectData.Properties["AddedCount"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AddedCount", value));
			}
		}
	}

	[Remote]
	public uint RemovedCount
	{
		get
		{
			CheckUninitializedProperty("RemovedCount");
			return (uint)base.ObjectData.Properties["RemovedCount"];
		}
		set
		{
			base.ObjectData.Properties["RemovedCount"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RemovedCount", value));
			}
		}
	}

	[Remote]
	public int RootLocationId
	{
		get
		{
			CheckUninitializedProperty("RootLocationId");
			return (int)base.ObjectData.Properties["RootLocationId"];
		}
		set
		{
			base.ObjectData.Properties["RootLocationId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RootLocationId", value));
			}
		}
	}

	[Remote]
	public uint UpdatedCount
	{
		get
		{
			CheckUninitializedProperty("UpdatedCount");
			return (uint)base.ObjectData.Properties["UpdatedCount"];
		}
		set
		{
			base.ObjectData.Properties["UpdatedCount"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "UpdatedCount", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public LocationUpdateResult(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ActiveAddedCount":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActiveAddedCount"] = reader.ReadUInt32();
			break;
		case "AddedCount":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AddedCount"] = reader.ReadUInt32();
			break;
		case "RemovedCount":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RemovedCount"] = reader.ReadUInt32();
			break;
		case "RootLocationId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RootLocationId"] = reader.ReadInt32();
			break;
		case "UpdatedCount":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UpdatedCount"] = reader.ReadUInt32();
			break;
		}
		return flag;
	}
}
