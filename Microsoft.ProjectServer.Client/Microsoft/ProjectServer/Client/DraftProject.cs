using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.DraftProject", ServerTypeId = "{e4ecf863-df42-46dd-b72a-d8c813969224}")]
public class DraftProject : Project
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
	public string CurrencyCode
	{
		get
		{
			CheckUninitializedProperty("CurrencyCode");
			return (string)base.ObjectData.Properties["CurrencyCode"];
		}
		set
		{
			base.ObjectData.Properties["CurrencyCode"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CurrencyCode", value));
			}
		}
	}

	[Remote]
	public int CurrencyDigits
	{
		get
		{
			CheckUninitializedProperty("CurrencyDigits");
			return (int)base.ObjectData.Properties["CurrencyDigits"];
		}
		set
		{
			base.ObjectData.Properties["CurrencyDigits"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CurrencyDigits", value));
			}
		}
	}

	[Remote]
	public CurrencySymbolPosition CurrencyPosition
	{
		get
		{
			CheckUninitializedProperty("CurrencyPosition");
			return (CurrencySymbolPosition)base.ObjectData.Properties["CurrencyPosition"];
		}
		set
		{
			base.ObjectData.Properties["CurrencyPosition"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CurrencyPosition", value));
			}
		}
	}

	[Remote]
	public string CurrencySymbol
	{
		get
		{
			CheckUninitializedProperty("CurrencySymbol");
			return (string)base.ObjectData.Properties["CurrencySymbol"];
		}
		set
		{
			base.ObjectData.Properties["CurrencySymbol"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CurrencySymbol", value));
			}
		}
	}

	[Remote]
	public DateTime CurrentDate
	{
		get
		{
			CheckUninitializedProperty("CurrentDate");
			return (DateTime)base.ObjectData.Properties["CurrentDate"];
		}
		set
		{
			base.ObjectData.Properties["CurrentDate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CurrentDate", value));
			}
		}
	}

	[Remote]
	public short DaysPerMonth
	{
		get
		{
			CheckUninitializedProperty("DaysPerMonth");
			return (short)base.ObjectData.Properties["DaysPerMonth"];
		}
		set
		{
			base.ObjectData.Properties["DaysPerMonth"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DaysPerMonth", value));
			}
		}
	}

	[Remote]
	public bool DefaultEffortDriven
	{
		get
		{
			CheckUninitializedProperty("DefaultEffortDriven");
			return (bool)base.ObjectData.Properties["DefaultEffortDriven"];
		}
		set
		{
			base.ObjectData.Properties["DefaultEffortDriven"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DefaultEffortDriven", value));
			}
		}
	}

	[Remote]
	public bool DefaultEstimatedDuration
	{
		get
		{
			CheckUninitializedProperty("DefaultEstimatedDuration");
			return (bool)base.ObjectData.Properties["DefaultEstimatedDuration"];
		}
		set
		{
			base.ObjectData.Properties["DefaultEstimatedDuration"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DefaultEstimatedDuration", value));
			}
		}
	}

	[Remote]
	public FixedCostAccrual DefaultFixedCostAccrual
	{
		get
		{
			CheckUninitializedProperty("DefaultFixedCostAccrual");
			return (FixedCostAccrual)base.ObjectData.Properties["DefaultFixedCostAccrual"];
		}
		set
		{
			base.ObjectData.Properties["DefaultFixedCostAccrual"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DefaultFixedCostAccrual", value));
			}
		}
	}

	[Remote]
	public double DefaultOvertimeRate
	{
		get
		{
			CheckUninitializedProperty("DefaultOvertimeRate");
			return (double)base.ObjectData.Properties["DefaultOvertimeRate"];
		}
		set
		{
			base.ObjectData.Properties["DefaultOvertimeRate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DefaultOvertimeRate", value));
			}
		}
	}

	[Remote]
	public double DefaultStandardRate
	{
		get
		{
			CheckUninitializedProperty("DefaultStandardRate");
			return (double)base.ObjectData.Properties["DefaultStandardRate"];
		}
		set
		{
			base.ObjectData.Properties["DefaultStandardRate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DefaultStandardRate", value));
			}
		}
	}

	[Remote]
	public TaskType DefaultTaskType
	{
		get
		{
			CheckUninitializedProperty("DefaultTaskType");
			return (TaskType)base.ObjectData.Properties["DefaultTaskType"];
		}
		set
		{
			base.ObjectData.Properties["DefaultTaskType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DefaultTaskType", value));
			}
		}
	}

	[Remote]
	public WorkFormat DefaultWorkFormat
	{
		get
		{
			CheckUninitializedProperty("DefaultWorkFormat");
			return (WorkFormat)base.ObjectData.Properties["DefaultWorkFormat"];
		}
		set
		{
			base.ObjectData.Properties["DefaultWorkFormat"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DefaultWorkFormat", value));
			}
		}
	}

	[Remote]
	public string Description
	{
		get
		{
			CheckUninitializedProperty("Description");
			return (string)base.ObjectData.Properties["Description"];
		}
		set
		{
			base.ObjectData.Properties["Description"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Description", value));
			}
		}
	}

	[Remote]
	public DateTime FinishDate
	{
		get
		{
			CheckUninitializedProperty("FinishDate");
			return (DateTime)base.ObjectData.Properties["FinishDate"];
		}
		set
		{
			base.ObjectData.Properties["FinishDate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "FinishDate", value));
			}
		}
	}

	[Remote]
	public short FiscalYearStartMonth
	{
		get
		{
			CheckUninitializedProperty("FiscalYearStartMonth");
			return (short)base.ObjectData.Properties["FiscalYearStartMonth"];
		}
		set
		{
			base.ObjectData.Properties["FiscalYearStartMonth"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "FiscalYearStartMonth", value));
			}
		}
	}

	[Remote]
	public DraftProject IncludeCustomFields
	{
		get
		{
			DraftProject draftProject;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("IncludeCustomFields", out var value))
			{
				draftProject = (DraftProject)value;
			}
			else
			{
				draftProject = new DraftProject(base.Context, new ObjectPathProperty(base.Context, base.Path, "IncludeCustomFields"));
				base.ObjectData.ClientObjectProperties["IncludeCustomFields"] = draftProject;
			}
			return draftProject;
		}
	}

	[Remote]
	public int MinutesPerDay
	{
		get
		{
			CheckUninitializedProperty("MinutesPerDay");
			return (int)base.ObjectData.Properties["MinutesPerDay"];
		}
		set
		{
			base.ObjectData.Properties["MinutesPerDay"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "MinutesPerDay", value));
			}
		}
	}

	[Remote]
	public int MinutesPerWeek
	{
		get
		{
			CheckUninitializedProperty("MinutesPerWeek");
			return (int)base.ObjectData.Properties["MinutesPerWeek"];
		}
		set
		{
			base.ObjectData.Properties["MinutesPerWeek"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "MinutesPerWeek", value));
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
	public bool NewTasksAreManual
	{
		get
		{
			CheckUninitializedProperty("NewTasksAreManual");
			return (bool)base.ObjectData.Properties["NewTasksAreManual"];
		}
		set
		{
			base.ObjectData.Properties["NewTasksAreManual"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "NewTasksAreManual", value));
			}
		}
	}

	[Remote]
	public bool NumberFiscalYearFromStart
	{
		get
		{
			CheckUninitializedProperty("NumberFiscalYearFromStart");
			return (bool)base.ObjectData.Properties["NumberFiscalYearFromStart"];
		}
		set
		{
			base.ObjectData.Properties["NumberFiscalYearFromStart"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "NumberFiscalYearFromStart", value));
			}
		}
	}

	[Remote]
	public User Owner
	{
		get
		{
			User user;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Owner", out var value))
			{
				user = (User)value;
			}
			else
			{
				user = new User(base.Context, new ObjectPathProperty(base.Context, base.Path, "Owner"));
				base.ObjectData.ClientObjectProperties["Owner"] = user;
			}
			return user;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["Owner"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Owner", value));
			}
		}
	}

	[Remote]
	public string ProjectIdentifier
	{
		get
		{
			CheckUninitializedProperty("ProjectIdentifier");
			return (string)base.ObjectData.Properties["ProjectIdentifier"];
		}
		set
		{
			base.ObjectData.Properties["ProjectIdentifier"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ProjectIdentifier", value));
			}
		}
	}

	[Remote]
	public DraftProjectResourceCollection ProjectResources
	{
		get
		{
			DraftProjectResourceCollection draftProjectResourceCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ProjectResources", out var value))
			{
				draftProjectResourceCollection = (DraftProjectResourceCollection)value;
			}
			else
			{
				draftProjectResourceCollection = new DraftProjectResourceCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "ProjectResources"));
				base.ObjectData.ClientObjectProperties["ProjectResources"] = draftProjectResourceCollection;
			}
			return draftProjectResourceCollection;
		}
	}

	[Remote]
	public bool ProtectedActualsSynch
	{
		get
		{
			CheckUninitializedProperty("ProtectedActualsSynch");
			return (bool)base.ObjectData.Properties["ProtectedActualsSynch"];
		}
		set
		{
			base.ObjectData.Properties["ProtectedActualsSynch"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ProtectedActualsSynch", value));
			}
		}
	}

	[Remote]
	public bool ShowEstimatedDurations
	{
		get
		{
			CheckUninitializedProperty("ShowEstimatedDurations");
			return (bool)base.ObjectData.Properties["ShowEstimatedDurations"];
		}
		set
		{
			base.ObjectData.Properties["ShowEstimatedDurations"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ShowEstimatedDurations", value));
			}
		}
	}

	[Remote]
	public DateTime StartDate
	{
		get
		{
			CheckUninitializedProperty("StartDate");
			return (DateTime)base.ObjectData.Properties["StartDate"];
		}
		set
		{
			base.ObjectData.Properties["StartDate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "StartDate", value));
			}
		}
	}

	[Remote]
	public DateTime StatusDate
	{
		get
		{
			CheckUninitializedProperty("StatusDate");
			return (DateTime)base.ObjectData.Properties["StatusDate"];
		}
		set
		{
			base.ObjectData.Properties["StatusDate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "StatusDate", value));
			}
		}
	}

	[Remote]
	public DraftTaskLinkCollection TaskLinks
	{
		get
		{
			DraftTaskLinkCollection draftTaskLinkCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("TaskLinks", out var value))
			{
				draftTaskLinkCollection = (DraftTaskLinkCollection)value;
			}
			else
			{
				draftTaskLinkCollection = new DraftTaskLinkCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "TaskLinks"));
				base.ObjectData.ClientObjectProperties["TaskLinks"] = draftTaskLinkCollection;
			}
			return draftTaskLinkCollection;
		}
	}

	[Remote]
	public DraftTaskCollection Tasks
	{
		get
		{
			DraftTaskCollection draftTaskCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Tasks", out var value))
			{
				draftTaskCollection = (DraftTaskCollection)value;
			}
			else
			{
				draftTaskCollection = new DraftTaskCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Tasks"));
				base.ObjectData.ClientObjectProperties["Tasks"] = draftTaskCollection;
			}
			return draftTaskCollection;
		}
	}

	[Remote]
	public TrackingMode TrackingMode
	{
		get
		{
			CheckUninitializedProperty("TrackingMode");
			return (TrackingMode)base.ObjectData.Properties["TrackingMode"];
		}
		set
		{
			base.ObjectData.Properties["TrackingMode"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TrackingMode", value));
			}
		}
	}

	[Remote]
	public DateTime UtilizationDate
	{
		get
		{
			CheckUninitializedProperty("UtilizationDate");
			return (DateTime)base.ObjectData.Properties["UtilizationDate"];
		}
		set
		{
			base.ObjectData.Properties["UtilizationDate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "UtilizationDate", value));
			}
		}
	}

	[Remote]
	public ProjectUtilizationType UtilizationType
	{
		get
		{
			CheckUninitializedProperty("UtilizationType");
			return (ProjectUtilizationType)base.ObjectData.Properties["UtilizationType"];
		}
		set
		{
			base.ObjectData.Properties["UtilizationType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "UtilizationType", value));
			}
		}
	}

	[Remote]
	public short WeekStartDay
	{
		get
		{
			CheckUninitializedProperty("WeekStartDay");
			return (short)base.ObjectData.Properties["WeekStartDay"];
		}
		set
		{
			base.ObjectData.Properties["WeekStartDay"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "WeekStartDay", value));
			}
		}
	}

	[Remote]
	public decimal WinprojVersion
	{
		get
		{
			CheckUninitializedProperty("WinprojVersion");
			return (decimal)base.ObjectData.Properties["WinprojVersion"];
		}
		set
		{
			base.ObjectData.Properties["WinprojVersion"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "WinprojVersion", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public DraftProject(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Assignments":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Assignments", Assignments, reader);
			Assignments.FromJson(reader);
			break;
		case "Calendar":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Calendar", Calendar, reader);
			Calendar.FromJson(reader);
			break;
		case "CurrencyCode":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CurrencyCode"] = reader.ReadString();
			break;
		case "CurrencyDigits":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CurrencyDigits"] = reader.ReadInt32();
			break;
		case "CurrencyPosition":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CurrencyPosition"] = reader.ReadEnum<CurrencySymbolPosition>();
			break;
		case "CurrencySymbol":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CurrencySymbol"] = reader.ReadString();
			break;
		case "CurrentDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CurrentDate"] = reader.ReadDateTime();
			break;
		case "DaysPerMonth":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DaysPerMonth"] = reader.ReadInt16();
			break;
		case "DefaultEffortDriven":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultEffortDriven"] = reader.ReadBoolean();
			break;
		case "DefaultEstimatedDuration":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultEstimatedDuration"] = reader.ReadBoolean();
			break;
		case "DefaultFixedCostAccrual":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultFixedCostAccrual"] = reader.ReadEnum<FixedCostAccrual>();
			break;
		case "DefaultOvertimeRate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultOvertimeRate"] = reader.ReadDouble();
			break;
		case "DefaultStandardRate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultStandardRate"] = reader.ReadDouble();
			break;
		case "DefaultTaskType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultTaskType"] = reader.ReadEnum<TaskType>();
			break;
		case "DefaultWorkFormat":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultWorkFormat"] = reader.ReadEnum<WorkFormat>();
			break;
		case "Description":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Description"] = reader.ReadString();
			break;
		case "FinishDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FinishDate"] = reader.ReadDateTime();
			break;
		case "FiscalYearStartMonth":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FiscalYearStartMonth"] = reader.ReadInt16();
			break;
		case "IncludeCustomFields":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("IncludeCustomFields", IncludeCustomFields, reader);
			IncludeCustomFields.FromJson(reader);
			break;
		case "MinutesPerDay":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MinutesPerDay"] = reader.ReadInt32();
			break;
		case "MinutesPerWeek":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MinutesPerWeek"] = reader.ReadInt32();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "NewTasksAreManual":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["NewTasksAreManual"] = reader.ReadBoolean();
			break;
		case "NumberFiscalYearFromStart":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["NumberFiscalYearFromStart"] = reader.ReadBoolean();
			break;
		case "Owner":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Owner", Owner, reader);
			Owner.FromJson(reader);
			break;
		case "ProjectIdentifier":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ProjectIdentifier"] = reader.ReadString();
			break;
		case "ProjectResources":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ProjectResources", ProjectResources, reader);
			ProjectResources.FromJson(reader);
			break;
		case "ProtectedActualsSynch":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ProtectedActualsSynch"] = reader.ReadBoolean();
			break;
		case "ShowEstimatedDurations":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ShowEstimatedDurations"] = reader.ReadBoolean();
			break;
		case "StartDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["StartDate"] = reader.ReadDateTime();
			break;
		case "StatusDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["StatusDate"] = reader.ReadDateTime();
			break;
		case "TaskLinks":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("TaskLinks", TaskLinks, reader);
			TaskLinks.FromJson(reader);
			break;
		case "Tasks":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Tasks", Tasks, reader);
			Tasks.FromJson(reader);
			break;
		case "TrackingMode":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TrackingMode"] = reader.ReadEnum<TrackingMode>();
			break;
		case "UtilizationDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UtilizationDate"] = reader.ReadDateTime();
			break;
		case "UtilizationType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UtilizationType"] = reader.ReadEnum<ProjectUtilizationType>();
			break;
		case "WeekStartDay":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WeekStartDay"] = reader.ReadInt16();
			break;
		case "WinprojVersion":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WinprojVersion"] = reader.ReadDecimal();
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
	public void Validate()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Validate", null);
		context.AddQuery(query);
	}

	[Remote]
	public virtual QueueJob Update()
	{
		ClientRuntimeContext context = base.Context;
		return new QueueJob(context, new ObjectPathMethod(context, base.Path, "Update", null));
	}

	[Remote]
	public QueueJob Publish(bool checkIn)
	{
		ClientRuntimeContext context = base.Context;
		QueueJob result = new QueueJob(context, new ObjectPathMethod(context, base.Path, "Publish", new object[1] { checkIn }));
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(base.Path);
		base.Context.AddQueryIdAndResultObject(objectIdentityQuery.Id, this);
		base.Context.AddQuery(objectIdentityQuery);
		return result;
	}

	[Remote]
	public QueueJob CheckIn(bool force)
	{
		ClientRuntimeContext context = base.Context;
		QueueJob result = new QueueJob(context, new ObjectPathMethod(context, base.Path, "CheckIn", new object[1] { force }));
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(base.Path);
		base.Context.AddQueryIdAndResultObject(objectIdentityQuery.Id, this);
		base.Context.AddQuery(objectIdentityQuery);
		return result;
	}
}
