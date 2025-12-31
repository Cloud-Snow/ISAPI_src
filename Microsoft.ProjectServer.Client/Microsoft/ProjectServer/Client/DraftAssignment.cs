using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a draft assignment.</summary>
[ScriptType("PS.DraftAssignment", ServerTypeId = "{88e665c2-924f-4da3-a217-9a361272ca7e}")]
public class DraftAssignment : Assignment
{
	/// <summary>Gets the custom field values for the assignment.</summary>
	/// <returns>The set of custom field values.</returns>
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

	/// <summary>Gets or sets the cost of work that has been performed by the resource on the assignment to date.</summary>
	/// <returns>The value of the actual cost.</returns>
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

	/// <summary>Gets or sets the actual date and time when an assignment was completed.</summary>
	/// <returns>The actual finish date and time.</returns>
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

	/// <summary>Gets or sets the actual amount of overtime work that the resource performed on the assignment.</summary>
	/// <returns>The actual amount of overtime work.</returns>
	[Remote]
	public string ActualOvertimeWork
	{
		get
		{
			CheckUninitializedProperty("ActualOvertimeWork");
			return (string)base.ObjectData.Properties["ActualOvertimeWork"];
		}
		set
		{
			base.ObjectData.Properties["ActualOvertimeWork"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ActualOvertimeWork", value));
			}
		}
	}

	[Remote]
	public TimeSpan ActualOvertimeWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("ActualOvertimeWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["ActualOvertimeWorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["ActualOvertimeWorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ActualOvertimeWorkTimeSpan", value));
			}
		}
	}

	/// <summary>Gets or sets the date and time that the resource actually started work on the assignment.</summary>
	/// <returns>The actual start date and time.</returns>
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

	/// <summary>Gets or sets the amount of work the resource has done on the assignment.</summary>
	/// <returns>The actual amount of work performed.</returns>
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

	/// <summary>Gets or sets the budgeted cost for the resource on the assignment.</summary>
	/// <returns>The value of the budgeted cost.</returns>
	[Remote]
	public double BudgetedCost
	{
		get
		{
			CheckUninitializedProperty("BudgetedCost");
			return (double)base.ObjectData.Properties["BudgetedCost"];
		}
		set
		{
			base.ObjectData.Properties["BudgetedCost"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "BudgetedCost", value));
			}
		}
	}

	/// <summary>Gets or sets the budgeted work for the resource on the assignment.</summary>
	/// <returns>The amount of budgeted work.</returns>
	[Remote]
	public string BudgetedWork
	{
		get
		{
			CheckUninitializedProperty("BudgetedWork");
			return (string)base.ObjectData.Properties["BudgetedWork"];
		}
		set
		{
			base.ObjectData.Properties["BudgetedWork"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "BudgetedWork", value));
			}
		}
	}

	[Remote]
	public TimeSpan BudgetedWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("BudgetedWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["BudgetedWorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["BudgetedWorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "BudgetedWorkTimeSpan", value));
			}
		}
	}

	/// <summary>Gets or sets the total projected cost for the assignment.</summary>
	/// <returns>The value of the total cost.</returns>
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

	/// <summary>Gets or sets the default booking type for the assignment.</summary>
	/// <returns>The value of the booking type (proposed, committed, or not specified).</returns>
	[Remote]
	public BookingType DefaultBookingType
	{
		get
		{
			CheckUninitializedProperty("DefaultBookingType");
			return (BookingType)base.ObjectData.Properties["DefaultBookingType"];
		}
		set
		{
			base.ObjectData.Properties["DefaultBookingType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DefaultBookingType", value));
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
	public bool IsWorkResource
	{
		get
		{
			CheckUninitializedProperty("IsWorkResource");
			return (bool)base.ObjectData.Properties["IsWorkResource"];
		}
		set
		{
			base.ObjectData.Properties["IsWorkResource"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsWorkResource", value));
			}
		}
	}

	[Remote]
	public string OvertimeWork
	{
		get
		{
			CheckUninitializedProperty("OvertimeWork");
			return (string)base.ObjectData.Properties["OvertimeWork"];
		}
		set
		{
			base.ObjectData.Properties["OvertimeWork"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "OvertimeWork", value));
			}
		}
	}

	[Remote]
	public TimeSpan OvertimeWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("OvertimeWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["OvertimeWorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["OvertimeWorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "OvertimeWorkTimeSpan", value));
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
	public DraftAssignment Parent
	{
		get
		{
			DraftAssignment draftAssignment;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Parent", out var value))
			{
				draftAssignment = (DraftAssignment)value;
			}
			else
			{
				draftAssignment = new DraftAssignment(base.Context, new ObjectPathProperty(base.Context, base.Path, "Parent"));
				base.ObjectData.ClientObjectProperties["Parent"] = draftAssignment;
			}
			return draftAssignment;
		}
	}

	[Remote]
	public int PercentWorkComplete
	{
		get
		{
			CheckUninitializedProperty("PercentWorkComplete");
			return (int)base.ObjectData.Properties["PercentWorkComplete"];
		}
		set
		{
			base.ObjectData.Properties["PercentWorkComplete"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "PercentWorkComplete", value));
			}
		}
	}

	[Remote]
	public string RegularWork
	{
		get
		{
			CheckUninitializedProperty("RegularWork");
			return (string)base.ObjectData.Properties["RegularWork"];
		}
		set
		{
			base.ObjectData.Properties["RegularWork"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RegularWork", value));
			}
		}
	}

	[Remote]
	public TimeSpan RegularWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("RegularWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["RegularWorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["RegularWorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RegularWorkTimeSpan", value));
			}
		}
	}

	[Remote]
	public string RemainingOvertimeWork
	{
		get
		{
			CheckUninitializedProperty("RemainingOvertimeWork");
			return (string)base.ObjectData.Properties["RemainingOvertimeWork"];
		}
		set
		{
			base.ObjectData.Properties["RemainingOvertimeWork"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RemainingOvertimeWork", value));
			}
		}
	}

	[Remote]
	public TimeSpan RemainingOvertimeWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("RemainingOvertimeWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["RemainingOvertimeWorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["RemainingOvertimeWorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RemainingOvertimeWorkTimeSpan", value));
			}
		}
	}

	[Remote]
	public string RemainingWork
	{
		get
		{
			CheckUninitializedProperty("RemainingWork");
			return (string)base.ObjectData.Properties["RemainingWork"];
		}
		set
		{
			base.ObjectData.Properties["RemainingWork"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RemainingWork", value));
			}
		}
	}

	[Remote]
	public TimeSpan RemainingWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("RemainingWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["RemainingWorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["RemainingWorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RemainingWorkTimeSpan", value));
			}
		}
	}

	[Remote]
	public DraftProjectResource Resource
	{
		get
		{
			DraftProjectResource draftProjectResource;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Resource", out var value))
			{
				draftProjectResource = (DraftProjectResource)value;
			}
			else
			{
				draftProjectResource = new DraftProjectResource(base.Context, new ObjectPathProperty(base.Context, base.Path, "Resource"));
				base.ObjectData.ClientObjectProperties["Resource"] = draftProjectResource;
			}
			return draftProjectResource;
		}
	}

	[Remote]
	public double ResourceCapacity
	{
		get
		{
			CheckUninitializedProperty("ResourceCapacity");
			return (double)base.ObjectData.Properties["ResourceCapacity"];
		}
		set
		{
			base.ObjectData.Properties["ResourceCapacity"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ResourceCapacity", value));
			}
		}
	}

	[Remote]
	public DraftTask Task
	{
		get
		{
			DraftTask draftTask;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Task", out var value))
			{
				draftTask = (DraftTask)value;
			}
			else
			{
				draftTask = new DraftTask(base.Context, new ObjectPathProperty(base.Context, base.Path, "Task"));
				base.ObjectData.ClientObjectProperties["Task"] = draftTask;
			}
			return draftTask;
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

	/// <summary>Creates an instance of the DraftAssignment class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public DraftAssignment(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="peekedName">The name of the property to initialize.</param>
	/// <param name="reader">The JsonReader object that initializes the property value from the JSON data.</param>
	protected override void InitNonPropertyFieldFromJson(string peekedName, JsonReader reader)
	{
		KeyValuePair<string, object> keyValuePair = reader.ReadKeyValue();
		FieldValues[keyValuePair.Key] = keyValuePair.Value;
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="peekedName">The name of the property to initialize.</param>
	/// <param name="reader">The JsonReader object that initializes the property value from the JSON data.</param>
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
		case "ActualOvertimeWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualOvertimeWork"] = reader.ReadString();
			break;
		case "ActualOvertimeWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualOvertimeWorkTimeSpan"] = reader.ReadTimeSpan();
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
		case "BudgetedCost":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BudgetedCost"] = reader.ReadDouble();
			break;
		case "BudgetedWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BudgetedWork"] = reader.ReadString();
			break;
		case "BudgetedWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BudgetedWorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "Cost":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Cost"] = reader.ReadDouble();
			break;
		case "DefaultBookingType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultBookingType"] = reader.ReadEnum<BookingType>();
			break;
		case "IsLockedByManager":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsLockedByManager"] = reader.ReadBoolean();
			break;
		case "IsWorkResource":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsWorkResource"] = reader.ReadBoolean();
			break;
		case "OvertimeWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OvertimeWork"] = reader.ReadString();
			break;
		case "OvertimeWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OvertimeWorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "Owner":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Owner", Owner, reader);
			Owner.FromJson(reader);
			break;
		case "Parent":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Parent", Parent, reader);
			Parent.FromJson(reader);
			break;
		case "PercentWorkComplete":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PercentWorkComplete"] = reader.ReadInt32();
			break;
		case "RegularWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RegularWork"] = reader.ReadString();
			break;
		case "RegularWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RegularWorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "RemainingOvertimeWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RemainingOvertimeWork"] = reader.ReadString();
			break;
		case "RemainingOvertimeWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RemainingOvertimeWorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "RemainingWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RemainingWork"] = reader.ReadString();
			break;
		case "RemainingWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RemainingWorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "Resource":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Resource", Resource, reader);
			Resource.FromJson(reader);
			break;
		case "ResourceCapacity":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ResourceCapacity"] = reader.ReadDouble();
			break;
		case "Task":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Task", Task, reader);
			Task.FromJson(reader);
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

	/// <summary>Reserved for internal use. Reloads all scalar properties that are associated with the DraftAssignment object.</summary>
	public override void RefreshLoad()
	{
		base.RefreshLoad();
		LoadExpandoFields();
	}

	/// <summary>Reserved for internal use. Initializes the extended properties that are associated with the DraftAssignment object.</summary>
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

	/// <summary>Deletes the draft assignment.</summary>
	[Remote]
	public void DeleteObject()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteObject", null);
		context.AddQuery(query);
		RemoveFromParentCollection();
	}
}
