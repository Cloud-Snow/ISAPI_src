using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents an assignment that is in a published project.</summary>
[ScriptType("PS.PublishedAssignment", ServerTypeId = "{f59471b1-0085-49e1-a31d-7a7038523ab4}")]
public class PublishedAssignment : Assignment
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
	}

	/// <summary>Gets the cost of work that has been performed by the resource on the assignment to date.</summary>
	/// <returns>The value of the actual cost.</returns>
	[Remote]
	public double ActualCost
	{
		get
		{
			CheckUninitializedProperty("ActualCost");
			return (double)base.ObjectData.Properties["ActualCost"];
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
	}

	/// <summary>Gets the actual amount of overtime work that the resource performed on the assignment.</summary>
	/// <returns>The actual amount of overtime work.</returns>
	[Remote]
	public string ActualOvertimeWork
	{
		get
		{
			CheckUninitializedProperty("ActualOvertimeWork");
			return (string)base.ObjectData.Properties["ActualOvertimeWork"];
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
	}

	/// <summary>Gets the date and time that the resource actually started work on the assignment.</summary>
	/// <returns>The actual start date and time.</returns>
	[Remote]
	public DateTime ActualStart
	{
		get
		{
			CheckUninitializedProperty("ActualStart");
			return (DateTime)base.ObjectData.Properties["ActualStart"];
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

	/// <summary>Gets the budgeted cost for the resource on the assignment.</summary>
	/// <returns>The value of the budgeted cost.</returns>
	[Remote]
	public double BudgetedCost
	{
		get
		{
			CheckUninitializedProperty("BudgetedCost");
			return (double)base.ObjectData.Properties["BudgetedCost"];
		}
	}

	/// <summary>Gets the budgeted work for the resource on the assignment.</summary>
	/// <returns>The amount of budgeted work.</returns>
	[Remote]
	public string BudgetedWork
	{
		get
		{
			CheckUninitializedProperty("BudgetedWork");
			return (string)base.ObjectData.Properties["BudgetedWork"];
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
	}

	[Remote]
	public bool IsLockedByManager
	{
		get
		{
			CheckUninitializedProperty("IsLockedByManager");
			return (bool)base.ObjectData.Properties["IsLockedByManager"];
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
	}

	[Remote]
	public string OvertimeWork
	{
		get
		{
			CheckUninitializedProperty("OvertimeWork");
			return (string)base.ObjectData.Properties["OvertimeWork"];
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
	}

	[Remote]
	public PublishedAssignment Parent
	{
		get
		{
			PublishedAssignment publishedAssignment;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Parent", out var value))
			{
				publishedAssignment = (PublishedAssignment)value;
			}
			else
			{
				publishedAssignment = new PublishedAssignment(base.Context, new ObjectPathProperty(base.Context, base.Path, "Parent"));
				base.ObjectData.ClientObjectProperties["Parent"] = publishedAssignment;
			}
			return publishedAssignment;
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
	}

	[Remote]
	public string RegularWork
	{
		get
		{
			CheckUninitializedProperty("RegularWork");
			return (string)base.ObjectData.Properties["RegularWork"];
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
	}

	[Remote]
	public string RemainingOvertimeWork
	{
		get
		{
			CheckUninitializedProperty("RemainingOvertimeWork");
			return (string)base.ObjectData.Properties["RemainingOvertimeWork"];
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
	}

	[Remote]
	public string RemainingWork
	{
		get
		{
			CheckUninitializedProperty("RemainingWork");
			return (string)base.ObjectData.Properties["RemainingWork"];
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
	}

	[Remote]
	public PublishedProjectResource Resource
	{
		get
		{
			PublishedProjectResource publishedProjectResource;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Resource", out var value))
			{
				publishedProjectResource = (PublishedProjectResource)value;
			}
			else
			{
				publishedProjectResource = new PublishedProjectResource(base.Context, new ObjectPathProperty(base.Context, base.Path, "Resource"));
				base.ObjectData.ClientObjectProperties["Resource"] = publishedProjectResource;
			}
			return publishedProjectResource;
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
	}

	[Remote]
	public PublishedTask Task
	{
		get
		{
			PublishedTask publishedTask;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Task", out var value))
			{
				publishedTask = (PublishedTask)value;
			}
			else
			{
				publishedTask = new PublishedTask(base.Context, new ObjectPathProperty(base.Context, base.Path, "Task"));
				base.ObjectData.ClientObjectProperties["Task"] = publishedTask;
			}
			return publishedTask;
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

	/// <summary>Creates an instance of the PublishedAssignment class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public PublishedAssignment(ClientRuntimeContext context, ObjectPath objectPath)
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

	/// <summary>Reserved for internal use. Reloads all scalar properties that are associated with the PublishedAssignment object.</summary>
	public override void RefreshLoad()
	{
		base.RefreshLoad();
		LoadExpandoFields();
	}

	/// <summary>Reserved for internal use. Initializes the extended properties that are associated with the PublishedAssignment object.</summary>
	protected override void LoadExpandoFields()
	{
		foreach (string key in FieldValues.Keys)
		{
			Retrieve(key);
		}
	}
}
