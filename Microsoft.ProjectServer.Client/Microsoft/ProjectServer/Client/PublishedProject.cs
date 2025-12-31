using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.PublishedProject", ServerTypeId = "{94083bd1-9d58-40b3-becf-c4703547d63c}")]
public class PublishedProject : Project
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
	}

	[Remote]
	public PublishedAssignmentCollection Assignments
	{
		get
		{
			PublishedAssignmentCollection publishedAssignmentCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Assignments", out var value))
			{
				publishedAssignmentCollection = (PublishedAssignmentCollection)value;
			}
			else
			{
				publishedAssignmentCollection = new PublishedAssignmentCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Assignments"));
				base.ObjectData.ClientObjectProperties["Assignments"] = publishedAssignmentCollection;
			}
			return publishedAssignmentCollection;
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
	}

	[Remote]
	public string CurrencyCode
	{
		get
		{
			CheckUninitializedProperty("CurrencyCode");
			return (string)base.ObjectData.Properties["CurrencyCode"];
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
	}

	[Remote]
	public CurrencySymbolPosition CurrencyPosition
	{
		get
		{
			CheckUninitializedProperty("CurrencyPosition");
			return (CurrencySymbolPosition)base.ObjectData.Properties["CurrencyPosition"];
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
	}

	[Remote]
	public DateTime CurrentDate
	{
		get
		{
			CheckUninitializedProperty("CurrentDate");
			return (DateTime)base.ObjectData.Properties["CurrentDate"];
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
	}

	[Remote]
	public bool DefaultEffortDriven
	{
		get
		{
			CheckUninitializedProperty("DefaultEffortDriven");
			return (bool)base.ObjectData.Properties["DefaultEffortDriven"];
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
	}

	[Remote]
	public FixedCostAccrual DefaultFixedCostAccrual
	{
		get
		{
			CheckUninitializedProperty("DefaultFixedCostAccrual");
			return (FixedCostAccrual)base.ObjectData.Properties["DefaultFixedCostAccrual"];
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
	}

	[Remote]
	public double DefaultStandardRate
	{
		get
		{
			CheckUninitializedProperty("DefaultStandardRate");
			return (double)base.ObjectData.Properties["DefaultStandardRate"];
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
	}

	[Remote]
	public WorkFormat DefaultWorkFormat
	{
		get
		{
			CheckUninitializedProperty("DefaultWorkFormat");
			return (WorkFormat)base.ObjectData.Properties["DefaultWorkFormat"];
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
	}

	[Remote]
	public DraftProject Draft
	{
		get
		{
			DraftProject draftProject;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Draft", out var value))
			{
				draftProject = (DraftProject)value;
			}
			else
			{
				draftProject = new DraftProject(base.Context, new ObjectPathProperty(base.Context, base.Path, "Draft"));
				base.ObjectData.ClientObjectProperties["Draft"] = draftProject;
			}
			return draftProject;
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
	}

	[Remote]
	public short FiscalYearStartMonth
	{
		get
		{
			CheckUninitializedProperty("FiscalYearStartMonth");
			return (short)base.ObjectData.Properties["FiscalYearStartMonth"];
		}
	}

	[Remote]
	public PublishedProject IncludeCustomFields
	{
		get
		{
			PublishedProject publishedProject;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("IncludeCustomFields", out var value))
			{
				publishedProject = (PublishedProject)value;
			}
			else
			{
				publishedProject = new PublishedProject(base.Context, new ObjectPathProperty(base.Context, base.Path, "IncludeCustomFields"));
				base.ObjectData.ClientObjectProperties["IncludeCustomFields"] = publishedProject;
			}
			return publishedProject;
		}
	}

	[Remote]
	public bool IsEnterpriseProject
	{
		get
		{
			CheckUninitializedProperty("IsEnterpriseProject");
			return (bool)base.ObjectData.Properties["IsEnterpriseProject"];
		}
		set
		{
			base.ObjectData.Properties["IsEnterpriseProject"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsEnterpriseProject", value));
			}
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
	}

	[Remote]
	public int MinutesPerWeek
	{
		get
		{
			CheckUninitializedProperty("MinutesPerWeek");
			return (int)base.ObjectData.Properties["MinutesPerWeek"];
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
	}

	[Remote]
	public bool NewTasksAreManual
	{
		get
		{
			CheckUninitializedProperty("NewTasksAreManual");
			return (bool)base.ObjectData.Properties["NewTasksAreManual"];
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
	}

	[Remote]
	public PublishedProjectResourceCollection ProjectResources
	{
		get
		{
			PublishedProjectResourceCollection publishedProjectResourceCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ProjectResources", out var value))
			{
				publishedProjectResourceCollection = (PublishedProjectResourceCollection)value;
			}
			else
			{
				publishedProjectResourceCollection = new PublishedProjectResourceCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "ProjectResources"));
				base.ObjectData.ClientObjectProperties["ProjectResources"] = publishedProjectResourceCollection;
			}
			return publishedProjectResourceCollection;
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
	}

	[Remote]
	public bool ShowEstimatedDurations
	{
		get
		{
			CheckUninitializedProperty("ShowEstimatedDurations");
			return (bool)base.ObjectData.Properties["ShowEstimatedDurations"];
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
	}

	[Remote]
	public DateTime StatusDate
	{
		get
		{
			CheckUninitializedProperty("StatusDate");
			return (DateTime)base.ObjectData.Properties["StatusDate"];
		}
	}

	[Remote]
	public PublishedTaskLinkCollection TaskLinks
	{
		get
		{
			PublishedTaskLinkCollection publishedTaskLinkCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("TaskLinks", out var value))
			{
				publishedTaskLinkCollection = (PublishedTaskLinkCollection)value;
			}
			else
			{
				publishedTaskLinkCollection = new PublishedTaskLinkCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "TaskLinks"));
				base.ObjectData.ClientObjectProperties["TaskLinks"] = publishedTaskLinkCollection;
			}
			return publishedTaskLinkCollection;
		}
	}

	[Remote]
	public PublishedTaskCollection Tasks
	{
		get
		{
			PublishedTaskCollection publishedTaskCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Tasks", out var value))
			{
				publishedTaskCollection = (PublishedTaskCollection)value;
			}
			else
			{
				publishedTaskCollection = new PublishedTaskCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Tasks"));
				base.ObjectData.ClientObjectProperties["Tasks"] = publishedTaskCollection;
			}
			return publishedTaskCollection;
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
	}

	[Remote]
	public DateTime UtilizationDate
	{
		get
		{
			CheckUninitializedProperty("UtilizationDate");
			return (DateTime)base.ObjectData.Properties["UtilizationDate"];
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
	}

	[Remote]
	public short WeekStartDay
	{
		get
		{
			CheckUninitializedProperty("WeekStartDay");
			return (short)base.ObjectData.Properties["WeekStartDay"];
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
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public PublishedProject(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Draft":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Draft", Draft, reader);
			Draft.FromJson(reader);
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
		case "IsEnterpriseProject":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsEnterpriseProject"] = reader.ReadBoolean();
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
	public DraftProject CheckOut()
	{
		ClientRuntimeContext context = base.Context;
		DraftProject draftProject = new DraftProject(context, new ObjectPathMethod(context, base.Path, "CheckOut", null));
		draftProject.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(draftProject.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, draftProject);
		context.AddQuery(objectIdentityQuery);
		ObjectIdentityQuery objectIdentityQuery2 = new ObjectIdentityQuery(base.Path);
		base.Context.AddQueryIdAndResultObject(objectIdentityQuery2.Id, this);
		base.Context.AddQuery(objectIdentityQuery2);
		return draftProject;
	}

	[Remote]
	public void SubmitToWorkflow()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SubmitToWorkflow", null);
		context.AddQuery(query);
	}

	[Remote]
	public QueueJob DeleteObject()
	{
		ClientRuntimeContext context = base.Context;
		QueueJob result = new QueueJob(context, new ObjectPathMethod(context, base.Path, "DeleteObject", null));
		RemoveFromParentCollection();
		return result;
	}

	[Remote]
	public QueueJob UpdateVisibilityCustomFields()
	{
		ClientRuntimeContext context = base.Context;
		return new QueueJob(context, new ObjectPathMethod(context, base.Path, "UpdateVisibilityCustomFields", null));
	}

	[Remote]
	public void CreateProjectSite(string siteName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "CreateProjectSite", new object[1] { siteName });
		context.AddQuery(query);
	}
}
