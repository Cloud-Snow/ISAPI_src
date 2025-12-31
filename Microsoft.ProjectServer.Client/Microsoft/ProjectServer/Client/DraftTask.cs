using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.DraftTask", ServerTypeId = "{e2abe8fc-b8d6-4149-85a8-acb96ef6174b}")]
public class DraftTask : Task
{
	public Dictionary<string, object> FieldValues
	{
		get
		{
			Dictionary<string, object> dictionary = null;
			object value = null;
			if (base.ObjectData.MethodReturnObjects.TryGetValue("$m_dict", out value))
			{
				dictionary = value as Dictionary<string, object>;
			}
			if (dictionary == null)
			{
				dictionary = new Dictionary<string, object>();
				base.ObjectData.MethodReturnObjects["$m_dict"] = dictionary;
			}
			return dictionary;
		}
	}

	public object this[string fieldName]
	{
		[PseudoRemote(Name = "GetFieldValue")]
		get
		{
			return GetFieldValue(fieldName);
		}
		[Remote(Name = "SetCustomFieldValue")]
		set
		{
			SetCustomFieldValue(fieldName, value);
		}
	}

	[Remote]
	public double ActualCost
	{
		get
		{
			CheckUninitializedProperty("ActualCost");
			return (double)base.ObjectData.Properties["ActualCost"];
		}
		set
		{
			base.ObjectData.Properties["ActualCost"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ActualCost", value));
			}
		}
	}

	[Remote]
	public DateTime ActualFinish
	{
		get
		{
			CheckUninitializedProperty("ActualFinish");
			return (DateTime)base.ObjectData.Properties["ActualFinish"];
		}
		set
		{
			base.ObjectData.Properties["ActualFinish"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ActualFinish", value));
			}
		}
	}

	[Remote]
	public DateTime ActualStart
	{
		get
		{
			CheckUninitializedProperty("ActualStart");
			return (DateTime)base.ObjectData.Properties["ActualStart"];
		}
		set
		{
			base.ObjectData.Properties["ActualStart"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ActualStart", value));
			}
		}
	}

	[Remote]
	public string ActualWork
	{
		get
		{
			CheckUninitializedProperty("ActualWork");
			return (string)base.ObjectData.Properties["ActualWork"];
		}
		set
		{
			base.ObjectData.Properties["ActualWork"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ActualWork", value));
			}
		}
	}

	[Remote]
	public TimeSpan ActualWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("ActualWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["ActualWorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["ActualWorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ActualWorkTimeSpan", value));
			}
		}
	}

	[Remote]
	public DraftAssignmentCollection Assignments
	{
		get
		{
			DraftAssignmentCollection draftAssignmentCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Assignments", out var value))
			{
				draftAssignmentCollection = (DraftAssignmentCollection)value;
			}
			else
			{
				draftAssignmentCollection = new DraftAssignmentCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Assignments"));
				base.ObjectData.ClientObjectProperties["Assignments"] = draftAssignmentCollection;
			}
			return draftAssignmentCollection;
		}
	}

	[Remote]
	public string BudgetWork
	{
		get
		{
			CheckUninitializedProperty("BudgetWork");
			return (string)base.ObjectData.Properties["BudgetWork"];
		}
		set
		{
			base.ObjectData.Properties["BudgetWork"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "BudgetWork", value));
			}
		}
	}

	[Remote]
	public TimeSpan BudgetWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("BudgetWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["BudgetWorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["BudgetWorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "BudgetWorkTimeSpan", value));
			}
		}
	}

	[Remote]
	public Calendar Calendar
	{
		get
		{
			Calendar calendar;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Calendar", out var value))
			{
				calendar = (Calendar)value;
			}
			else
			{
				calendar = new Calendar(base.Context, new ObjectPathProperty(base.Context, base.Path, "Calendar"));
				base.ObjectData.ClientObjectProperties["Calendar"] = calendar;
			}
			return calendar;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["Calendar"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Calendar", value));
			}
		}
	}

	[Remote]
	public DateTime Completion
	{
		get
		{
			CheckUninitializedProperty("Completion");
			return (DateTime)base.ObjectData.Properties["Completion"];
		}
		set
		{
			base.ObjectData.Properties["Completion"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Completion", value));
			}
		}
	}

	[Remote]
	public DateTime ConstraintStartEnd
	{
		get
		{
			CheckUninitializedProperty("ConstraintStartEnd");
			return (DateTime)base.ObjectData.Properties["ConstraintStartEnd"];
		}
		set
		{
			base.ObjectData.Properties["ConstraintStartEnd"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ConstraintStartEnd", value));
			}
		}
	}

	[Remote]
	public ConstraintType ConstraintType
	{
		get
		{
			CheckUninitializedProperty("ConstraintType");
			return (ConstraintType)base.ObjectData.Properties["ConstraintType"];
		}
		set
		{
			base.ObjectData.Properties["ConstraintType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ConstraintType", value));
			}
		}
	}

	[Remote]
	public double Cost
	{
		get
		{
			CheckUninitializedProperty("Cost");
			return (double)base.ObjectData.Properties["Cost"];
		}
		set
		{
			base.ObjectData.Properties["Cost"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Cost", value));
			}
		}
	}

	[Remote]
	public DateTime Deadline
	{
		get
		{
			CheckUninitializedProperty("Deadline");
			return (DateTime)base.ObjectData.Properties["Deadline"];
		}
		set
		{
			base.ObjectData.Properties["Deadline"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Deadline", value));
			}
		}
	}

	[Remote]
	public string Duration
	{
		get
		{
			CheckUninitializedProperty("Duration");
			return (string)base.ObjectData.Properties["Duration"];
		}
		set
		{
			base.ObjectData.Properties["Duration"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Duration", value));
			}
		}
	}

	[Remote]
	public TimeSpan DurationTimeSpan
	{
		get
		{
			CheckUninitializedProperty("DurationTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["DurationTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["DurationTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DurationTimeSpan", value));
			}
		}
	}

	[Remote]
	public DateTime Finish
	{
		get
		{
			CheckUninitializedProperty("Finish");
			return (DateTime)base.ObjectData.Properties["Finish"];
		}
		set
		{
			base.ObjectData.Properties["Finish"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Finish", value));
			}
		}
	}

	[Remote]
	public string FinishText
	{
		get
		{
			CheckUninitializedProperty("FinishText");
			return (string)base.ObjectData.Properties["FinishText"];
		}
		set
		{
			base.ObjectData.Properties["FinishText"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "FinishText", value));
			}
		}
	}

	[Remote]
	public double FixedCost
	{
		get
		{
			CheckUninitializedProperty("FixedCost");
			return (double)base.ObjectData.Properties["FixedCost"];
		}
		set
		{
			base.ObjectData.Properties["FixedCost"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "FixedCost", value));
			}
		}
	}

	[Remote]
	public bool IsActive
	{
		get
		{
			CheckUninitializedProperty("IsActive");
			return (bool)base.ObjectData.Properties["IsActive"];
		}
		set
		{
			base.ObjectData.Properties["IsActive"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsActive", value));
			}
		}
	}

	[Remote]
	public bool IsLockedByManager
	{
		get
		{
			CheckUninitializedProperty("IsLockedByManager");
			return (bool)base.ObjectData.Properties["IsLockedByManager"];
		}
		set
		{
			base.ObjectData.Properties["IsLockedByManager"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsLockedByManager", value));
			}
		}
	}

	[Remote]
	public bool IsManual
	{
		get
		{
			CheckUninitializedProperty("IsManual");
			return (bool)base.ObjectData.Properties["IsManual"];
		}
		set
		{
			base.ObjectData.Properties["IsManual"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsManual", value));
			}
		}
	}

	[Remote]
	public bool IsMarked
	{
		get
		{
			CheckUninitializedProperty("IsMarked");
			return (bool)base.ObjectData.Properties["IsMarked"];
		}
		set
		{
			base.ObjectData.Properties["IsMarked"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsMarked", value));
			}
		}
	}

	[Remote]
	public bool IsMilestone
	{
		get
		{
			CheckUninitializedProperty("IsMilestone");
			return (bool)base.ObjectData.Properties["IsMilestone"];
		}
		set
		{
			base.ObjectData.Properties["IsMilestone"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsMilestone", value));
			}
		}
	}

	[Remote]
	public bool LevelingAdjustsAssignments
	{
		get
		{
			CheckUninitializedProperty("LevelingAdjustsAssignments");
			return (bool)base.ObjectData.Properties["LevelingAdjustsAssignments"];
		}
		set
		{
			base.ObjectData.Properties["LevelingAdjustsAssignments"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LevelingAdjustsAssignments", value));
			}
		}
	}

	[Remote]
	public bool LevelingCanSplit
	{
		get
		{
			CheckUninitializedProperty("LevelingCanSplit");
			return (bool)base.ObjectData.Properties["LevelingCanSplit"];
		}
		set
		{
			base.ObjectData.Properties["LevelingCanSplit"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LevelingCanSplit", value));
			}
		}
	}

	[Remote]
	public string Name
	{
		get
		{
			CheckUninitializedProperty("Name");
			return (string)base.ObjectData.Properties["Name"];
		}
		set
		{
			base.ObjectData.Properties["Name"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Name", value));
			}
		}
	}

	[Remote]
	public int OutlineLevel
	{
		get
		{
			CheckUninitializedProperty("OutlineLevel");
			return (int)base.ObjectData.Properties["OutlineLevel"];
		}
		set
		{
			base.ObjectData.Properties["OutlineLevel"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "OutlineLevel", value));
			}
		}
	}

	[Remote]
	public DraftTask Parent
	{
		get
		{
			DraftTask draftTask;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Parent", out var value))
			{
				draftTask = (DraftTask)value;
			}
			else
			{
				draftTask = new DraftTask(base.Context, new ObjectPathProperty(base.Context, base.Path, "Parent"));
				base.ObjectData.ClientObjectProperties["Parent"] = draftTask;
			}
			return draftTask;
		}
	}

	[Remote]
	public int PercentComplete
	{
		get
		{
			CheckUninitializedProperty("PercentComplete");
			return (int)base.ObjectData.Properties["PercentComplete"];
		}
		set
		{
			base.ObjectData.Properties["PercentComplete"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "PercentComplete", value));
			}
		}
	}

	[Remote]
	public int PercentPhysicalWorkComplete
	{
		get
		{
			CheckUninitializedProperty("PercentPhysicalWorkComplete");
			return (int)base.ObjectData.Properties["PercentPhysicalWorkComplete"];
		}
		set
		{
			base.ObjectData.Properties["PercentPhysicalWorkComplete"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "PercentPhysicalWorkComplete", value));
			}
		}
	}

	[Remote]
	public DraftTaskLinkCollection Predecessors
	{
		get
		{
			DraftTaskLinkCollection draftTaskLinkCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Predecessors", out var value))
			{
				draftTaskLinkCollection = (DraftTaskLinkCollection)value;
			}
			else
			{
				draftTaskLinkCollection = new DraftTaskLinkCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Predecessors"));
				base.ObjectData.ClientObjectProperties["Predecessors"] = draftTaskLinkCollection;
			}
			return draftTaskLinkCollection;
		}
	}

	[Remote]
	public int Priority
	{
		get
		{
			CheckUninitializedProperty("Priority");
			return (int)base.ObjectData.Properties["Priority"];
		}
		set
		{
			if (base.Context.ValidateOnClient)
			{
				if (value < 0)
				{
					throw ClientUtility.CreateArgumentException("value");
				}
				if (value > 1000)
				{
					throw ClientUtility.CreateArgumentException("value");
				}
			}
			base.ObjectData.Properties["Priority"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Priority", value));
			}
		}
	}

	[Remote]
	public string RemainingDuration
	{
		get
		{
			CheckUninitializedProperty("RemainingDuration");
			return (string)base.ObjectData.Properties["RemainingDuration"];
		}
		set
		{
			base.ObjectData.Properties["RemainingDuration"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RemainingDuration", value));
			}
		}
	}

	[Remote]
	public TimeSpan RemainingDurationTimeSpan
	{
		get
		{
			CheckUninitializedProperty("RemainingDurationTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["RemainingDurationTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["RemainingDurationTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RemainingDurationTimeSpan", value));
			}
		}
	}

	[Remote]
	public DateTime Start
	{
		get
		{
			CheckUninitializedProperty("Start");
			return (DateTime)base.ObjectData.Properties["Start"];
		}
		set
		{
			base.ObjectData.Properties["Start"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Start", value));
			}
		}
	}

	[Remote]
	public string StartText
	{
		get
		{
			CheckUninitializedProperty("StartText");
			return (string)base.ObjectData.Properties["StartText"];
		}
		set
		{
			base.ObjectData.Properties["StartText"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "StartText", value));
			}
		}
	}

	[Remote]
	public DraftTaskLinkCollection Successors
	{
		get
		{
			DraftTaskLinkCollection draftTaskLinkCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Successors", out var value))
			{
				draftTaskLinkCollection = (DraftTaskLinkCollection)value;
			}
			else
			{
				draftTaskLinkCollection = new DraftTaskLinkCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Successors"));
				base.ObjectData.ClientObjectProperties["Successors"] = draftTaskLinkCollection;
			}
			return draftTaskLinkCollection;
		}
	}

	[Remote]
	public bool UsePercentPhysicalWorkComplete
	{
		get
		{
			CheckUninitializedProperty("UsePercentPhysicalWorkComplete");
			return (bool)base.ObjectData.Properties["UsePercentPhysicalWorkComplete"];
		}
		set
		{
			base.ObjectData.Properties["UsePercentPhysicalWorkComplete"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "UsePercentPhysicalWorkComplete", value));
			}
		}
	}

	[Remote]
	public string Work
	{
		get
		{
			CheckUninitializedProperty("Work");
			return (string)base.ObjectData.Properties["Work"];
		}
		set
		{
			base.ObjectData.Properties["Work"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Work", value));
			}
		}
	}

	[Remote]
	public TimeSpan WorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("WorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["WorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["WorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "WorkTimeSpan", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public DraftTask(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override void InitNonPropertyFieldFromJson(string peekedName, JsonReader reader)
	{
		KeyValuePair<string, object> keyValuePair = reader.ReadKeyValue();
		FieldValues[keyValuePair.Key] = keyValuePair.Value;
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
		case "ActualCost":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualCost"] = reader.ReadDouble();
			break;
		case "ActualFinish":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualFinish"] = reader.ReadDateTime();
			break;
		case "ActualStart":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualStart"] = reader.ReadDateTime();
			break;
		case "ActualWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualWork"] = reader.ReadString();
			break;
		case "ActualWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualWorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "Assignments":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Assignments", Assignments, reader);
			Assignments.FromJson(reader);
			break;
		case "BudgetWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BudgetWork"] = reader.ReadString();
			break;
		case "BudgetWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BudgetWorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "Calendar":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Calendar", Calendar, reader);
			Calendar.FromJson(reader);
			break;
		case "Completion":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Completion"] = reader.ReadDateTime();
			break;
		case "ConstraintStartEnd":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ConstraintStartEnd"] = reader.ReadDateTime();
			break;
		case "ConstraintType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ConstraintType"] = reader.ReadEnum<ConstraintType>();
			break;
		case "Cost":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Cost"] = reader.ReadDouble();
			break;
		case "Deadline":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Deadline"] = reader.ReadDateTime();
			break;
		case "Duration":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Duration"] = reader.ReadString();
			break;
		case "DurationTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DurationTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "Finish":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Finish"] = reader.ReadDateTime();
			break;
		case "FinishText":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FinishText"] = reader.ReadString();
			break;
		case "FixedCost":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FixedCost"] = reader.ReadDouble();
			break;
		case "IsActive":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsActive"] = reader.ReadBoolean();
			break;
		case "IsLockedByManager":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsLockedByManager"] = reader.ReadBoolean();
			break;
		case "IsManual":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsManual"] = reader.ReadBoolean();
			break;
		case "IsMarked":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsMarked"] = reader.ReadBoolean();
			break;
		case "IsMilestone":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsMilestone"] = reader.ReadBoolean();
			break;
		case "LevelingAdjustsAssignments":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LevelingAdjustsAssignments"] = reader.ReadBoolean();
			break;
		case "LevelingCanSplit":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LevelingCanSplit"] = reader.ReadBoolean();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "OutlineLevel":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OutlineLevel"] = reader.ReadInt32();
			break;
		case "Parent":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Parent", Parent, reader);
			Parent.FromJson(reader);
			break;
		case "PercentComplete":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PercentComplete"] = reader.ReadInt32();
			break;
		case "PercentPhysicalWorkComplete":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PercentPhysicalWorkComplete"] = reader.ReadInt32();
			break;
		case "Predecessors":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Predecessors", Predecessors, reader);
			Predecessors.FromJson(reader);
			break;
		case "Priority":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Priority"] = reader.ReadInt32();
			break;
		case "RemainingDuration":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RemainingDuration"] = reader.ReadString();
			break;
		case "RemainingDurationTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RemainingDurationTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "Start":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Start"] = reader.ReadDateTime();
			break;
		case "StartText":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["StartText"] = reader.ReadString();
			break;
		case "Successors":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Successors", Successors, reader);
			Successors.FromJson(reader);
			break;
		case "UsePercentPhysicalWorkComplete":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UsePercentPhysicalWorkComplete"] = reader.ReadBoolean();
			break;
		case "Work":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Work"] = reader.ReadString();
			break;
		case "WorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		}
		return flag;
	}

	[PseudoRemote]
	internal object GetFieldValue(string fieldName)
	{
		object value = null;
		if (FieldValues.TryGetValue(fieldName, out value))
		{
			return value;
		}
		throw new PropertyOrFieldNotInitializedException();
	}

	public override void RefreshLoad()
	{
		base.RefreshLoad();
		LoadExpandoFields();
	}

	protected override void LoadExpandoFields()
	{
		foreach (string key in FieldValues.Keys)
		{
			Retrieve(key);
		}
	}

	[Remote]
	internal void SetCustomFieldValue(string fieldName, object value)
	{
		ClientRuntimeContext context = base.Context;
		FieldValues[fieldName] = value;
		ClientAction query = new ClientActionInvokeMethod(this, "SetCustomFieldValue", new object[2] { fieldName, value });
		context?.AddQuery(query);
	}

	[Remote]
	public void DeleteObject()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteObject", null);
		context.AddQuery(query);
		RemoveFromParentCollection();
	}
}
