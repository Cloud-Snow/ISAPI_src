using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.ChangeInformation", ServerTypeId = "{1f849fb0-4fcb-4a54-9b01-9152b9e482d3}")]
public class ChangeInformation : ClientObject
{
	[Remote]
	public ChangedItemType ItemType
	{
		get
		{
			CheckUninitializedProperty("ItemType");
			return (ChangedItemType)base.ObjectData.Properties["ItemType"];
		}
		set
		{
			base.ObjectData.Properties["ItemType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ItemType", value));
			}
		}
	}

	[Remote]
	public ChangedOperationType OperationType
	{
		get
		{
			CheckUninitializedProperty("OperationType");
			return (ChangedOperationType)base.ObjectData.Properties["OperationType"];
		}
		set
		{
			base.ObjectData.Properties["OperationType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "OperationType", value));
			}
		}
	}

	[Remote]
	public DateTime StartTime
	{
		get
		{
			CheckUninitializedProperty("StartTime");
			return (DateTime)base.ObjectData.Properties["StartTime"];
		}
		set
		{
			base.ObjectData.Properties["StartTime"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "StartTime", value));
			}
		}
	}

	[Remote]
	public TimeSpan WithinTimeSpan
	{
		get
		{
			CheckUninitializedProperty("WithinTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["WithinTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["WithinTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "WithinTimeSpan", value));
			}
		}
	}

	public ChangeInformation(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{1f849fb0-4fcb-4a54-9b01-9152b9e482d3}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ChangeInformation(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ItemType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ItemType"] = reader.ReadEnum<ChangedItemType>();
			break;
		case "OperationType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OperationType"] = reader.ReadEnum<ChangedOperationType>();
			break;
		case "StartTime":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["StartTime"] = reader.ReadDateTime();
			break;
		case "WithinTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WithinTimeSpan"] = reader.ReadTimeSpan();
			break;
		}
		return flag;
	}
}
