using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.UserSettings", ServerTypeId = "{bea67fb5-fb82-4388-b0e7-174baa0eb51a}")]
public sealed class UserSettings : ClientObject
{
	[Remote]
	public int DaysAfterCurrentDateTimelineEnds
	{
		get
		{
			CheckUninitializedProperty("DaysAfterCurrentDateTimelineEnds");
			return (int)base.ObjectData.Properties["DaysAfterCurrentDateTimelineEnds"];
		}
		set
		{
			base.ObjectData.Properties["DaysAfterCurrentDateTimelineEnds"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DaysAfterCurrentDateTimelineEnds", value));
			}
		}
	}

	[Remote]
	public int DaysATaskIsConsideredNewTask
	{
		get
		{
			CheckUninitializedProperty("DaysATaskIsConsideredNewTask");
			return (int)base.ObjectData.Properties["DaysATaskIsConsideredNewTask"];
		}
		set
		{
			base.ObjectData.Properties["DaysATaskIsConsideredNewTask"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DaysATaskIsConsideredNewTask", value));
			}
		}
	}

	[Remote]
	public int DaysBeforeCurrentDateTimelineStarts
	{
		get
		{
			CheckUninitializedProperty("DaysBeforeCurrentDateTimelineStarts");
			return (int)base.ObjectData.Properties["DaysBeforeCurrentDateTimelineStarts"];
		}
		set
		{
			base.ObjectData.Properties["DaysBeforeCurrentDateTimelineStarts"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DaysBeforeCurrentDateTimelineStarts", value));
			}
		}
	}

	[Remote]
	public int[] ImportantLocationIds
	{
		get
		{
			CheckUninitializedProperty("ImportantLocationIds");
			return (int[])base.ObjectData.Properties["ImportantLocationIds"];
		}
		set
		{
			base.ObjectData.Properties["ImportantLocationIds"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ImportantLocationIds", value));
			}
		}
	}

	[Remote]
	public int ImportantTasksLimit
	{
		get
		{
			CheckUninitializedProperty("ImportantTasksLimit");
			return (int)base.ObjectData.Properties["ImportantTasksLimit"];
		}
		set
		{
			base.ObjectData.Properties["ImportantTasksLimit"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ImportantTasksLimit", value));
			}
		}
	}

	[Remote]
	public int InactiveMonthsBeforeLocationExpiration
	{
		get
		{
			CheckUninitializedProperty("InactiveMonthsBeforeLocationExpiration");
			return (int)base.ObjectData.Properties["InactiveMonthsBeforeLocationExpiration"];
		}
		set
		{
			base.ObjectData.Properties["InactiveMonthsBeforeLocationExpiration"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "InactiveMonthsBeforeLocationExpiration", value));
			}
		}
	}

	[Remote]
	public int LateTasksLimit
	{
		get
		{
			CheckUninitializedProperty("LateTasksLimit");
			return (int)base.ObjectData.Properties["LateTasksLimit"];
		}
		set
		{
			base.ObjectData.Properties["LateTasksLimit"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LateTasksLimit", value));
			}
		}
	}

	[Remote]
	public int OldTasksLimit
	{
		get
		{
			CheckUninitializedProperty("OldTasksLimit");
			return (int)base.ObjectData.Properties["OldTasksLimit"];
		}
		set
		{
			base.ObjectData.Properties["OldTasksLimit"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "OldTasksLimit", value));
			}
		}
	}

	[Remote]
	public int UpcomingTasksLimit
	{
		get
		{
			CheckUninitializedProperty("UpcomingTasksLimit");
			return (int)base.ObjectData.Properties["UpcomingTasksLimit"];
		}
		set
		{
			base.ObjectData.Properties["UpcomingTasksLimit"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "UpcomingTasksLimit", value));
			}
		}
	}

	public UserSettings(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{bea67fb5-fb82-4388-b0e7-174baa0eb51a}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public UserSettings(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "DaysAfterCurrentDateTimelineEnds":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DaysAfterCurrentDateTimelineEnds"] = reader.ReadInt32();
			break;
		case "DaysATaskIsConsideredNewTask":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DaysATaskIsConsideredNewTask"] = reader.ReadInt32();
			break;
		case "DaysBeforeCurrentDateTimelineStarts":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DaysBeforeCurrentDateTimelineStarts"] = reader.ReadInt32();
			break;
		case "ImportantLocationIds":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ImportantLocationIds"] = reader.ReadInt32Array();
			break;
		case "ImportantTasksLimit":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ImportantTasksLimit"] = reader.ReadInt32();
			break;
		case "InactiveMonthsBeforeLocationExpiration":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["InactiveMonthsBeforeLocationExpiration"] = reader.ReadInt32();
			break;
		case "LateTasksLimit":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LateTasksLimit"] = reader.ReadInt32();
			break;
		case "OldTasksLimit":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OldTasksLimit"] = reader.ReadInt32();
			break;
		case "UpcomingTasksLimit":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UpcomingTasksLimit"] = reader.ReadInt32();
			break;
		}
		return flag;
	}
}
