using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.ProjectSummaryTask", ServerTypeId = "{468c000b-be49-4d3b-90ed-82e73748a590}")]
public class ProjectSummaryTask : Task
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
	public double ActualCost
	{
		get
		{
			CheckUninitializedProperty("ActualCost");
			return (double)base.ObjectData.Properties["ActualCost"];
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
	}

	[Remote]
	public TimeSpan ActualWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("ActualWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["ActualWorkTimeSpan"];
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
	}

	[Remote]
	public TimeSpan BudgetWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("BudgetWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["BudgetWorkTimeSpan"];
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
	}

	[Remote]
	public string Duration
	{
		get
		{
			CheckUninitializedProperty("Duration");
			return (string)base.ObjectData.Properties["Duration"];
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
	}

	[Remote]
	public DateTime Finish
	{
		get
		{
			CheckUninitializedProperty("Finish");
			return (DateTime)base.ObjectData.Properties["Finish"];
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
	public int PercentComplete
	{
		get
		{
			CheckUninitializedProperty("PercentComplete");
			return (int)base.ObjectData.Properties["PercentComplete"];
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
	}

	[Remote]
	public DateTime Start
	{
		get
		{
			CheckUninitializedProperty("Start");
			return (DateTime)base.ObjectData.Properties["Start"];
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
	}

	[Remote]
	public string Work
	{
		get
		{
			CheckUninitializedProperty("Work");
			return (string)base.ObjectData.Properties["Work"];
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
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ProjectSummaryTask(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Cost":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Cost"] = reader.ReadDouble();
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
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "PercentComplete":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PercentComplete"] = reader.ReadInt32();
			break;
		case "Priority":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Priority"] = reader.ReadInt32();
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
}
