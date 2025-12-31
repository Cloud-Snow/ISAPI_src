using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Contains the common properties for draft assignments and published assignments.</summary>
[ScriptType("PS.Assignment", ServerTypeId = "{aaced30f-e1e9-484f-b262-ae4e62b3359a}")]
public class Assignment : ClientObject
{
	/// <summary>Gets the actual cost of work performed (ACWP) for the assignment to date.</summary>
	/// <returns>The value of the ACWP.</returns>
	[Remote]
	public double ActualCostWorkPerformed
	{
		get
		{
			CheckUninitializedProperty("ActualCostWorkPerformed");
			return (double)base.ObjectData.Properties["ActualCostWorkPerformed"];
		}
	}

	/// <summary>Gets the actual overtime cost for the assignment.</summary>
	/// <returns>The value of the overtime cost.</returns>
	[Remote]
	public double ActualOvertimeCost
	{
		get
		{
			CheckUninitializedProperty("ActualOvertimeCost");
			return (double)base.ObjectData.Properties["ActualOvertimeCost"];
		}
	}

	/// <summary>Gets the total planned costs of the assignment.</summary>
	/// <returns>The value of the baseline cost.</returns>
	[Remote]
	public double BaselineCost
	{
		get
		{
			CheckUninitializedProperty("BaselineCost");
			return (double)base.ObjectData.Properties["BaselineCost"];
		}
	}

	/// <summary>Gets the cost per use of a resource on an assignment, at the time of the project baseline.</summary>
	/// <returns>The value of the baseline cost per use.</returns>
	[Remote]
	public double BaselineCostPerUse
	{
		get
		{
			CheckUninitializedProperty("BaselineCostPerUse");
			return (double)base.ObjectData.Properties["BaselineCostPerUse"];
		}
	}

	/// <summary>Gets the planned completion date for an assignment, at the time of the project baseline.</summary>
	/// <returns>The planned completion date.</returns>
	[Remote]
	public DateTime BaselineFinish
	{
		get
		{
			CheckUninitializedProperty("BaselineFinish");
			return (DateTime)base.ObjectData.Properties["BaselineFinish"];
		}
	}

	/// <summary>Gets the planned start date for an assignment, at the time of the project baseline.</summary>
	/// <returns>The planned start date.</returns>
	[Remote]
	public DateTime BaselineStart
	{
		get
		{
			CheckUninitializedProperty("BaselineStart");
			return (DateTime)base.ObjectData.Properties["BaselineStart"];
		}
	}

	/// <summary>Gets total planned person-hours scheduled for an assignment, at the time of the project baseline.</summary>
	/// <returns>The total planned hours.</returns>
	[Remote]
	public string BaselineWork
	{
		get
		{
			CheckUninitializedProperty("BaselineWork");
			return (string)base.ObjectData.Properties["BaselineWork"];
		}
	}

	[Remote]
	public TimeSpan BaselineWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("BaselineWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["BaselineWorkTimeSpan"];
		}
	}

	/// <summary>Gets the budgeted cost of work performed (BCWP).</summary>
	/// <returns>The value of the BCWP.</returns>
	[Remote]
	public double BudgetedCostWorkPerformed
	{
		get
		{
			CheckUninitializedProperty("BudgetedCostWorkPerformed");
			return (double)base.ObjectData.Properties["BudgetedCostWorkPerformed"];
		}
	}

	[Remote]
	public double BudgetedCostWorkScheduled
	{
		get
		{
			CheckUninitializedProperty("BudgetedCostWorkScheduled");
			return (double)base.ObjectData.Properties["BudgetedCostWorkScheduled"];
		}
	}

	/// <summary>Gets the cost variance (CV), which is the difference between the baseline cost and the total cost of the assignment.</summary>
	/// <returns>The value of the CV.</returns>
	[Remote]
	public double CostVariance
	{
		get
		{
			CheckUninitializedProperty("CostVariance");
			return (double)base.ObjectData.Properties["CostVariance"];
		}
	}

	/// <summary>Gets the cost variance at completion (VAC) for the assignment.</summary>
	/// <returns>The value of the VAC.</returns>
	[Remote]
	public double CostVarianceAtCompletion
	{
		get
		{
			CheckUninitializedProperty("CostVarianceAtCompletion");
			return (double)base.ObjectData.Properties["CostVarianceAtCompletion"];
		}
	}

	/// <summary>Gets the date when the assignment was created.</summary>
	/// <returns>The date of creation.</returns>
	[Remote]
	public DateTime Created
	{
		get
		{
			CheckUninitializedProperty("Created");
			return (DateTime)base.ObjectData.Properties["Created"];
		}
	}

	/// <summary>Gets the current cost variance (CV).</summary>
	/// <returns>The value of the current CV.</returns>
	[Remote]
	public double CurrentCostVariance
	{
		get
		{
			CheckUninitializedProperty("CurrentCostVariance");
			return (double)base.ObjectData.Properties["CurrentCostVariance"];
		}
	}

	/// <summary>Gets the collection of custom fields for the assignment.</summary>
	/// <returns>The custom field collection.</returns>
	[Remote]
	public CustomFieldCollection CustomFields
	{
		get
		{
			CustomFieldCollection customFieldCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("CustomFields", out var value))
			{
				customFieldCollection = (CustomFieldCollection)value;
			}
			else
			{
				customFieldCollection = new CustomFieldCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "CustomFields"));
				base.ObjectData.ClientObjectProperties["CustomFields"] = customFieldCollection;
			}
			return customFieldCollection;
		}
	}

	[Remote]
	public string Delay
	{
		get
		{
			CheckUninitializedProperty("Delay");
			return (string)base.ObjectData.Properties["Delay"];
		}
	}

	[Remote]
	public TimeSpan DelayTimeSpan
	{
		get
		{
			CheckUninitializedProperty("DelayTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["DelayTimeSpan"];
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

	/// <summary>Gets the variance of the finish date of the assignment.</summary>
	/// <returns>The duration of the finish variance. For example, 2d (two days) or 3w (three weeks).</returns>
	[Remote]
	public string FinishVariance
	{
		get
		{
			CheckUninitializedProperty("FinishVariance");
			return (string)base.ObjectData.Properties["FinishVariance"];
		}
	}

	[Remote]
	public TimeSpan FinishVarianceTimeSpan
	{
		get
		{
			CheckUninitializedProperty("FinishVarianceTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["FinishVarianceTimeSpan"];
		}
	}

	/// <summary>Gets the GUID of the assignment.</summary>
	/// <returns>The unique identifier.</returns>
	[Remote]
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
		}
	}

	/// <summary>Gets a value that shows whether the resource has accepted the assignment.</summary>
	/// <returns>True if the assignment is confirmed; otherwise, False.</returns>
	[Remote]
	public bool IsConfirmed
	{
		get
		{
			CheckUninitializedProperty("IsConfirmed");
			return (bool)base.ObjectData.Properties["IsConfirmed"];
		}
	}

	/// <summary>Gets a value that indicates whether the resource is overallocated during the time of the assignment.</summary>
	/// <returns>True if the resource is overallocated; otherwise, False.</returns>
	[Remote]
	public bool IsOverAllocated
	{
		get
		{
			CheckUninitializedProperty("IsOverAllocated");
			return (bool)base.ObjectData.Properties["IsOverAllocated"];
		}
	}

	/// <summary>Gets a value that indicates whether the assignment is published.</summary>
	/// <returns>True if the assignment is published; otherwise, False.</returns>
	[Remote]
	public bool IsPublished
	{
		get
		{
			CheckUninitializedProperty("IsPublished");
			return (bool)base.ObjectData.Properties["IsPublished"];
		}
	}

	/// <summary>Gets a value that shows whether the assignment update has been sent to the resource.</summary>
	/// <returns>True if the assignment update is sent to the resource; otherwise, False.</returns>
	[Remote]
	public bool IsResponsePending
	{
		get
		{
			CheckUninitializedProperty("IsResponsePending");
			return (bool)base.ObjectData.Properties["IsResponsePending"];
		}
	}

	/// <summary>Gets a value that indicates whether an assignment update should be sent to the resource.</summary>
	/// <returns>True if the assignment needs an update; otherwise, False.</returns>
	[Remote]
	public bool IsUpdateNeeded
	{
		get
		{
			CheckUninitializedProperty("IsUpdateNeeded");
			return (bool)base.ObjectData.Properties["IsUpdateNeeded"];
		}
	}

	/// <summary>Gets the amount of time that resource leveling can delay the assignment from its early start date.</summary>
	/// <returns>The duration of the leveling delay. For example, 2d (two days) or 3w (three weeks).</returns>
	[Remote]
	public string LevelingDelay
	{
		get
		{
			CheckUninitializedProperty("LevelingDelay");
			return (string)base.ObjectData.Properties["LevelingDelay"];
		}
	}

	[Remote]
	public TimeSpan LevelingDelayTimeSpan
	{
		get
		{
			CheckUninitializedProperty("LevelingDelayTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["LevelingDelayTimeSpan"];
		}
	}

	/// <summary>Gets the date when the assignment was modified.</summary>
	/// <returns>The date of modification.</returns>
	[Remote]
	public DateTime Modified
	{
		get
		{
			CheckUninitializedProperty("Modified");
			return (DateTime)base.ObjectData.Properties["Modified"];
		}
	}

	[Remote]
	public string Notes
	{
		get
		{
			CheckUninitializedProperty("Notes");
			return (string)base.ObjectData.Properties["Notes"];
		}
	}

	/// <summary>Gets the total overtime cost of the assignment.</summary>
	/// <returns>The value of the overtime cost.</returns>
	[Remote]
	public double OvertimeCost
	{
		get
		{
			CheckUninitializedProperty("OvertimeCost");
			return (double)base.ObjectData.Properties["OvertimeCost"];
		}
	}

	/// <summary>Gets the total remaining cost of the assignment, as scheduled.</summary>
	/// <returns>The value of the remaining cost.</returns>
	[Remote]
	public double RemainingCost
	{
		get
		{
			CheckUninitializedProperty("RemainingCost");
			return (double)base.ObjectData.Properties["RemainingCost"];
		}
	}

	/// <summary>Gets the scheduled remaining overtime cost of the assignment.</summary>
	/// <returns>The value of the remaining overtime cost.</returns>
	[Remote]
	public double RemainingOvertimeCost
	{
		get
		{
			CheckUninitializedProperty("RemainingOvertimeCost");
			return (double)base.ObjectData.Properties["RemainingOvertimeCost"];
		}
	}

	/// <summary>Gets the date and time when a resource resumes work on the assignment.</summary>
	/// <returns>The date when the resource resumes work.</returns>
	[Remote]
	public DateTime Resume
	{
		get
		{
			CheckUninitializedProperty("Resume");
			return (DateTime)base.ObjectData.Properties["Resume"];
		}
	}

	/// <summary>Gets the schedule cost variance (CV), which is the difference between the baseline cost and the scheduled cost of the assignment.</summary>
	/// <returns>The value of the schedule cost variance.</returns>
	[Remote]
	public double ScheduleCostVariance
	{
		get
		{
			CheckUninitializedProperty("ScheduleCostVariance");
			return (double)base.ObjectData.Properties["ScheduleCostVariance"];
		}
	}

	/// <summary>Gets the date and time that a resource is scheduled to start the assignment.</summary>
	/// <returns>The assignment start date.</returns>
	[Remote]
	public DateTime Start
	{
		get
		{
			CheckUninitializedProperty("Start");
			return (DateTime)base.ObjectData.Properties["Start"];
		}
	}

	/// <summary>Gets the variance of the start date of the assignment.</summary>
	/// <returns>The duration of the start variance. For example, 2d (two days) or 3w (three weeks).</returns>
	[Remote]
	public string StartVariance
	{
		get
		{
			CheckUninitializedProperty("StartVariance");
			return (string)base.ObjectData.Properties["StartVariance"];
		}
	}

	[Remote]
	public TimeSpan StartVarianceTimeSpan
	{
		get
		{
			CheckUninitializedProperty("StartVarianceTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["StartVarianceTimeSpan"];
		}
	}

	/// <summary>Gets the date and time when a resource stops work on the assignment.</summary>
	/// <returns>The stop date.</returns>
	[Remote]
	public DateTime Stop
	{
		get
		{
			CheckUninitializedProperty("Stop");
			return (DateTime)base.ObjectData.Properties["Stop"];
		}
	}

	[Remote]
	public WorkContourType WorkContourType
	{
		get
		{
			CheckUninitializedProperty("WorkContourType");
			return (WorkContourType)base.ObjectData.Properties["WorkContourType"];
		}
	}

	/// <summary>Gets the difference between baseline work and currently scheduled work on the assignment.</summary>
	/// <returns>The value of the work variance.</returns>
	[Remote]
	public string WorkVariance
	{
		get
		{
			CheckUninitializedProperty("WorkVariance");
			return (string)base.ObjectData.Properties["WorkVariance"];
		}
	}

	[Remote]
	public TimeSpan WorkVarianceTimeSpan
	{
		get
		{
			CheckUninitializedProperty("WorkVarianceTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["WorkVarianceTimeSpan"];
		}
	}

	/// <summary>Creates an instance of the Assignment class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public Assignment(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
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
		case "ActualCostWorkPerformed":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualCostWorkPerformed"] = reader.ReadDouble();
			break;
		case "ActualOvertimeCost":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualOvertimeCost"] = reader.ReadDouble();
			break;
		case "BaselineCost":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BaselineCost"] = reader.ReadDouble();
			break;
		case "BaselineCostPerUse":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BaselineCostPerUse"] = reader.ReadDouble();
			break;
		case "BaselineFinish":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BaselineFinish"] = reader.ReadDateTime();
			break;
		case "BaselineStart":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BaselineStart"] = reader.ReadDateTime();
			break;
		case "BaselineWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BaselineWork"] = reader.ReadString();
			break;
		case "BaselineWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BaselineWorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "BudgetedCostWorkPerformed":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BudgetedCostWorkPerformed"] = reader.ReadDouble();
			break;
		case "BudgetedCostWorkScheduled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BudgetedCostWorkScheduled"] = reader.ReadDouble();
			break;
		case "CostVariance":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CostVariance"] = reader.ReadDouble();
			break;
		case "CostVarianceAtCompletion":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CostVarianceAtCompletion"] = reader.ReadDouble();
			break;
		case "Created":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Created"] = reader.ReadDateTime();
			break;
		case "CurrentCostVariance":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CurrentCostVariance"] = reader.ReadDouble();
			break;
		case "CustomFields":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("CustomFields", CustomFields, reader);
			CustomFields.FromJson(reader);
			break;
		case "Delay":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Delay"] = reader.ReadString();
			break;
		case "DelayTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DelayTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "Finish":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Finish"] = reader.ReadDateTime();
			break;
		case "FinishVariance":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FinishVariance"] = reader.ReadString();
			break;
		case "FinishVarianceTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FinishVarianceTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "IsConfirmed":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsConfirmed"] = reader.ReadBoolean();
			break;
		case "IsOverAllocated":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsOverAllocated"] = reader.ReadBoolean();
			break;
		case "IsPublished":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsPublished"] = reader.ReadBoolean();
			break;
		case "IsResponsePending":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsResponsePending"] = reader.ReadBoolean();
			break;
		case "IsUpdateNeeded":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsUpdateNeeded"] = reader.ReadBoolean();
			break;
		case "LevelingDelay":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LevelingDelay"] = reader.ReadString();
			break;
		case "LevelingDelayTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LevelingDelayTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "Modified":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Modified"] = reader.ReadDateTime();
			break;
		case "Notes":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Notes"] = reader.ReadString();
			break;
		case "OvertimeCost":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OvertimeCost"] = reader.ReadDouble();
			break;
		case "RemainingCost":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RemainingCost"] = reader.ReadDouble();
			break;
		case "RemainingOvertimeCost":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RemainingOvertimeCost"] = reader.ReadDouble();
			break;
		case "Resume":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Resume"] = reader.ReadDateTime();
			break;
		case "ScheduleCostVariance":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ScheduleCostVariance"] = reader.ReadDouble();
			break;
		case "Start":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Start"] = reader.ReadDateTime();
			break;
		case "StartVariance":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["StartVariance"] = reader.ReadString();
			break;
		case "StartVarianceTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["StartVarianceTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "Stop":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Stop"] = reader.ReadDateTime();
			break;
		case "WorkContourType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WorkContourType"] = reader.ReadEnum<WorkContourType>();
			break;
		case "WorkVariance":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WorkVariance"] = reader.ReadString();
			break;
		case "WorkVarianceTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WorkVarianceTimeSpan"] = reader.ReadTimeSpan();
			break;
		}
		return flag;
	}
}
