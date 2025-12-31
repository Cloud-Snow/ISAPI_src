using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.Task", ServerTypeId = "{007c628f-e1dd-4787-8bcd-7831952571f2}")]
public class Task : ClientObject
{
	[Remote]
	public double ActualCostWorkPerformed
	{
		get
		{
			CheckUninitializedProperty("ActualCostWorkPerformed");
			return (double)base.ObjectData.Properties["ActualCostWorkPerformed"];
		}
	}

	[Remote]
	public string ActualDuration
	{
		get
		{
			CheckUninitializedProperty("ActualDuration");
			return (string)base.ObjectData.Properties["ActualDuration"];
		}
	}

	[Remote]
	public TimeSpan ActualDurationTimeSpan
	{
		get
		{
			CheckUninitializedProperty("ActualDurationTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["ActualDurationTimeSpan"];
		}
	}

	[Remote]
	public double ActualOvertimeCost
	{
		get
		{
			CheckUninitializedProperty("ActualOvertimeCost");
			return (double)base.ObjectData.Properties["ActualOvertimeCost"];
		}
	}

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

	[Remote]
	public double BaselineCost
	{
		get
		{
			CheckUninitializedProperty("BaselineCost");
			return (double)base.ObjectData.Properties["BaselineCost"];
		}
	}

	[Remote]
	public string BaselineDuration
	{
		get
		{
			CheckUninitializedProperty("BaselineDuration");
			return (string)base.ObjectData.Properties["BaselineDuration"];
		}
	}

	[Remote]
	public TimeSpan BaselineDurationTimeSpan
	{
		get
		{
			CheckUninitializedProperty("BaselineDurationTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["BaselineDurationTimeSpan"];
		}
	}

	[Remote]
	public DateTime BaselineFinish
	{
		get
		{
			CheckUninitializedProperty("BaselineFinish");
			return (DateTime)base.ObjectData.Properties["BaselineFinish"];
		}
	}

	[Remote]
	public DateTime BaselineStart
	{
		get
		{
			CheckUninitializedProperty("BaselineStart");
			return (DateTime)base.ObjectData.Properties["BaselineStart"];
		}
	}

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

	[Remote]
	public double BudgetCost
	{
		get
		{
			CheckUninitializedProperty("BudgetCost");
			return (double)base.ObjectData.Properties["BudgetCost"];
		}
	}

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

	[Remote]
	public string Contact
	{
		get
		{
			CheckUninitializedProperty("Contact");
			return (string)base.ObjectData.Properties["Contact"];
		}
	}

	[Remote]
	public double CostPerformanceIndex
	{
		get
		{
			CheckUninitializedProperty("CostPerformanceIndex");
			return (double)base.ObjectData.Properties["CostPerformanceIndex"];
		}
	}

	[Remote]
	public double CostVariance
	{
		get
		{
			CheckUninitializedProperty("CostVariance");
			return (double)base.ObjectData.Properties["CostVariance"];
		}
	}

	[Remote]
	public double CostVarianceAtCompletion
	{
		get
		{
			CheckUninitializedProperty("CostVarianceAtCompletion");
			return (double)base.ObjectData.Properties["CostVarianceAtCompletion"];
		}
	}

	[Remote]
	public int CostVariancePercentage
	{
		get
		{
			CheckUninitializedProperty("CostVariancePercentage");
			return (int)base.ObjectData.Properties["CostVariancePercentage"];
		}
	}

	[Remote]
	public DateTime Created
	{
		get
		{
			CheckUninitializedProperty("Created");
			return (DateTime)base.ObjectData.Properties["Created"];
		}
	}

	[Remote]
	public double CurrentCostVariance
	{
		get
		{
			CheckUninitializedProperty("CurrentCostVariance");
			return (double)base.ObjectData.Properties["CurrentCostVariance"];
		}
	}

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
	public string DurationVariance
	{
		get
		{
			CheckUninitializedProperty("DurationVariance");
			return (string)base.ObjectData.Properties["DurationVariance"];
		}
	}

	[Remote]
	public TimeSpan DurationVarianceTimeSpan
	{
		get
		{
			CheckUninitializedProperty("DurationVarianceTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["DurationVarianceTimeSpan"];
		}
	}

	[Remote]
	public DateTime EarliestFinish
	{
		get
		{
			CheckUninitializedProperty("EarliestFinish");
			return (DateTime)base.ObjectData.Properties["EarliestFinish"];
		}
	}

	[Remote]
	public DateTime EarliestStart
	{
		get
		{
			CheckUninitializedProperty("EarliestStart");
			return (DateTime)base.ObjectData.Properties["EarliestStart"];
		}
	}

	[Remote]
	public double EstimateAtCompletion
	{
		get
		{
			CheckUninitializedProperty("EstimateAtCompletion");
			return (double)base.ObjectData.Properties["EstimateAtCompletion"];
		}
	}

	[Remote]
	public string FinishSlack
	{
		get
		{
			CheckUninitializedProperty("FinishSlack");
			return (string)base.ObjectData.Properties["FinishSlack"];
		}
	}

	[Remote]
	public TimeSpan FinishSlackTimeSpan
	{
		get
		{
			CheckUninitializedProperty("FinishSlackTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["FinishSlackTimeSpan"];
		}
	}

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

	[Remote]
	public FixedCostAccrual FixedCostAccrual
	{
		get
		{
			CheckUninitializedProperty("FixedCostAccrual");
			return (FixedCostAccrual)base.ObjectData.Properties["FixedCostAccrual"];
		}
	}

	[Remote]
	public string FreeSlack
	{
		get
		{
			CheckUninitializedProperty("FreeSlack");
			return (string)base.ObjectData.Properties["FreeSlack"];
		}
	}

	[Remote]
	public TimeSpan FreeSlackTimeSpan
	{
		get
		{
			CheckUninitializedProperty("FreeSlackTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["FreeSlackTimeSpan"];
		}
	}

	[Remote]
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public bool IgnoreResourceCalendar
	{
		get
		{
			CheckUninitializedProperty("IgnoreResourceCalendar");
			return (bool)base.ObjectData.Properties["IgnoreResourceCalendar"];
		}
	}

	[Remote]
	public bool IsCritical
	{
		get
		{
			CheckUninitializedProperty("IsCritical");
			return (bool)base.ObjectData.Properties["IsCritical"];
		}
	}

	[Remote]
	public bool IsEffortDriven
	{
		get
		{
			CheckUninitializedProperty("IsEffortDriven");
			return (bool)base.ObjectData.Properties["IsEffortDriven"];
		}
	}

	[Remote]
	public bool IsExternalTask
	{
		get
		{
			CheckUninitializedProperty("IsExternalTask");
			return (bool)base.ObjectData.Properties["IsExternalTask"];
		}
	}

	[Remote]
	public bool IsOverAllocated
	{
		get
		{
			CheckUninitializedProperty("IsOverAllocated");
			return (bool)base.ObjectData.Properties["IsOverAllocated"];
		}
	}

	[Remote]
	public bool IsRecurring
	{
		get
		{
			CheckUninitializedProperty("IsRecurring");
			return (bool)base.ObjectData.Properties["IsRecurring"];
		}
	}

	[Remote]
	public bool IsRecurringSummary
	{
		get
		{
			CheckUninitializedProperty("IsRecurringSummary");
			return (bool)base.ObjectData.Properties["IsRecurringSummary"];
		}
	}

	[Remote]
	public bool IsRolledUp
	{
		get
		{
			CheckUninitializedProperty("IsRolledUp");
			return (bool)base.ObjectData.Properties["IsRolledUp"];
		}
	}

	[Remote]
	public bool IsSubProject
	{
		get
		{
			CheckUninitializedProperty("IsSubProject");
			return (bool)base.ObjectData.Properties["IsSubProject"];
		}
	}

	[Remote]
	public bool IsSubProjectReadOnly
	{
		get
		{
			CheckUninitializedProperty("IsSubProjectReadOnly");
			return (bool)base.ObjectData.Properties["IsSubProjectReadOnly"];
		}
	}

	[Remote]
	public bool IsSubProjectScheduledFromFinish
	{
		get
		{
			CheckUninitializedProperty("IsSubProjectScheduledFromFinish");
			return (bool)base.ObjectData.Properties["IsSubProjectScheduledFromFinish"];
		}
	}

	[Remote]
	public bool IsSummary
	{
		get
		{
			CheckUninitializedProperty("IsSummary");
			return (bool)base.ObjectData.Properties["IsSummary"];
		}
	}

	[Remote]
	public DateTime LatestFinish
	{
		get
		{
			CheckUninitializedProperty("LatestFinish");
			return (DateTime)base.ObjectData.Properties["LatestFinish"];
		}
	}

	[Remote]
	public DateTime LatestStart
	{
		get
		{
			CheckUninitializedProperty("LatestStart");
			return (DateTime)base.ObjectData.Properties["LatestStart"];
		}
	}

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

	[Remote]
	public string OutlinePosition
	{
		get
		{
			CheckUninitializedProperty("OutlinePosition");
			return (string)base.ObjectData.Properties["OutlinePosition"];
		}
	}

	[Remote]
	public double OvertimeCost
	{
		get
		{
			CheckUninitializedProperty("OvertimeCost");
			return (double)base.ObjectData.Properties["OvertimeCost"];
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
	public int PercentWorkComplete
	{
		get
		{
			CheckUninitializedProperty("PercentWorkComplete");
			return (int)base.ObjectData.Properties["PercentWorkComplete"];
		}
	}

	[Remote]
	public DateTime PreLevelingFinish
	{
		get
		{
			CheckUninitializedProperty("PreLevelingFinish");
			return (DateTime)base.ObjectData.Properties["PreLevelingFinish"];
		}
	}

	[Remote]
	public DateTime PreLevelingStart
	{
		get
		{
			CheckUninitializedProperty("PreLevelingStart");
			return (DateTime)base.ObjectData.Properties["PreLevelingStart"];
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
	public double RemainingCost
	{
		get
		{
			CheckUninitializedProperty("RemainingCost");
			return (double)base.ObjectData.Properties["RemainingCost"];
		}
	}

	[Remote]
	public double RemainingOvertimeCost
	{
		get
		{
			CheckUninitializedProperty("RemainingOvertimeCost");
			return (double)base.ObjectData.Properties["RemainingOvertimeCost"];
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
	public DateTime Resume
	{
		get
		{
			CheckUninitializedProperty("Resume");
			return (DateTime)base.ObjectData.Properties["Resume"];
		}
	}

	[Remote]
	public double ScheduleCostVariance
	{
		get
		{
			CheckUninitializedProperty("ScheduleCostVariance");
			return (double)base.ObjectData.Properties["ScheduleCostVariance"];
		}
	}

	[Remote]
	public string ScheduledDuration
	{
		get
		{
			CheckUninitializedProperty("ScheduledDuration");
			return (string)base.ObjectData.Properties["ScheduledDuration"];
		}
	}

	[Remote]
	public TimeSpan ScheduledDurationTimeSpan
	{
		get
		{
			CheckUninitializedProperty("ScheduledDurationTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["ScheduledDurationTimeSpan"];
		}
	}

	[Remote]
	public DateTime ScheduledFinish
	{
		get
		{
			CheckUninitializedProperty("ScheduledFinish");
			return (DateTime)base.ObjectData.Properties["ScheduledFinish"];
		}
	}

	[Remote]
	public DateTime ScheduledStart
	{
		get
		{
			CheckUninitializedProperty("ScheduledStart");
			return (DateTime)base.ObjectData.Properties["ScheduledStart"];
		}
	}

	[Remote]
	public double SchedulePerformanceIndex
	{
		get
		{
			CheckUninitializedProperty("SchedulePerformanceIndex");
			return (double)base.ObjectData.Properties["SchedulePerformanceIndex"];
		}
	}

	[Remote]
	public int ScheduleVariancePercentage
	{
		get
		{
			CheckUninitializedProperty("ScheduleVariancePercentage");
			return (int)base.ObjectData.Properties["ScheduleVariancePercentage"];
		}
	}

	[Remote]
	public string StartSlack
	{
		get
		{
			CheckUninitializedProperty("StartSlack");
			return (string)base.ObjectData.Properties["StartSlack"];
		}
	}

	[Remote]
	public TimeSpan StartSlackTimeSpan
	{
		get
		{
			CheckUninitializedProperty("StartSlackTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["StartSlackTimeSpan"];
		}
	}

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
	public PublishedProject SubProject
	{
		get
		{
			PublishedProject publishedProject;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("SubProject", out var value))
			{
				publishedProject = (PublishedProject)value;
			}
			else
			{
				publishedProject = new PublishedProject(base.Context, new ObjectPathProperty(base.Context, base.Path, "SubProject"));
				base.ObjectData.ClientObjectProperties["SubProject"] = publishedProject;
			}
			return publishedProject;
		}
	}

	[Remote]
	public TaskType TaskType
	{
		get
		{
			CheckUninitializedProperty("TaskType");
			return (TaskType)base.ObjectData.Properties["TaskType"];
		}
	}

	[Remote]
	public double ToCompletePerformanceIndex
	{
		get
		{
			CheckUninitializedProperty("ToCompletePerformanceIndex");
			return (double)base.ObjectData.Properties["ToCompletePerformanceIndex"];
		}
	}

	[Remote]
	public string TotalSlack
	{
		get
		{
			CheckUninitializedProperty("TotalSlack");
			return (string)base.ObjectData.Properties["TotalSlack"];
		}
	}

	[Remote]
	public TimeSpan TotalSlackTimeSpan
	{
		get
		{
			CheckUninitializedProperty("TotalSlackTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["TotalSlackTimeSpan"];
		}
	}

	[Remote]
	public string WorkBreakdownStructure
	{
		get
		{
			CheckUninitializedProperty("WorkBreakdownStructure");
			return (string)base.ObjectData.Properties["WorkBreakdownStructure"];
		}
	}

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

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Task(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ActualCostWorkPerformed":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualCostWorkPerformed"] = reader.ReadDouble();
			break;
		case "ActualDuration":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualDuration"] = reader.ReadString();
			break;
		case "ActualDurationTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualDurationTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "ActualOvertimeCost":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualOvertimeCost"] = reader.ReadDouble();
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
		case "BaselineCost":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BaselineCost"] = reader.ReadDouble();
			break;
		case "BaselineDuration":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BaselineDuration"] = reader.ReadString();
			break;
		case "BaselineDurationTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BaselineDurationTimeSpan"] = reader.ReadTimeSpan();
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
		case "BudgetCost":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BudgetCost"] = reader.ReadDouble();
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
		case "Contact":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Contact"] = reader.ReadString();
			break;
		case "CostPerformanceIndex":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CostPerformanceIndex"] = reader.ReadDouble();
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
		case "CostVariancePercentage":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CostVariancePercentage"] = reader.ReadInt32();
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
		case "DurationVariance":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DurationVariance"] = reader.ReadString();
			break;
		case "DurationVarianceTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DurationVarianceTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "EarliestFinish":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EarliestFinish"] = reader.ReadDateTime();
			break;
		case "EarliestStart":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EarliestStart"] = reader.ReadDateTime();
			break;
		case "EstimateAtCompletion":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EstimateAtCompletion"] = reader.ReadDouble();
			break;
		case "FinishSlack":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FinishSlack"] = reader.ReadString();
			break;
		case "FinishSlackTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FinishSlackTimeSpan"] = reader.ReadTimeSpan();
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
		case "FixedCostAccrual":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FixedCostAccrual"] = reader.ReadEnum<FixedCostAccrual>();
			break;
		case "FreeSlack":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FreeSlack"] = reader.ReadString();
			break;
		case "FreeSlackTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FreeSlackTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "IgnoreResourceCalendar":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IgnoreResourceCalendar"] = reader.ReadBoolean();
			break;
		case "IsCritical":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsCritical"] = reader.ReadBoolean();
			break;
		case "IsEffortDriven":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsEffortDriven"] = reader.ReadBoolean();
			break;
		case "IsExternalTask":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsExternalTask"] = reader.ReadBoolean();
			break;
		case "IsOverAllocated":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsOverAllocated"] = reader.ReadBoolean();
			break;
		case "IsRecurring":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsRecurring"] = reader.ReadBoolean();
			break;
		case "IsRecurringSummary":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsRecurringSummary"] = reader.ReadBoolean();
			break;
		case "IsRolledUp":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsRolledUp"] = reader.ReadBoolean();
			break;
		case "IsSubProject":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsSubProject"] = reader.ReadBoolean();
			break;
		case "IsSubProjectReadOnly":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsSubProjectReadOnly"] = reader.ReadBoolean();
			break;
		case "IsSubProjectScheduledFromFinish":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsSubProjectScheduledFromFinish"] = reader.ReadBoolean();
			break;
		case "IsSummary":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsSummary"] = reader.ReadBoolean();
			break;
		case "LatestFinish":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LatestFinish"] = reader.ReadDateTime();
			break;
		case "LatestStart":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LatestStart"] = reader.ReadDateTime();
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
		case "OutlinePosition":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OutlinePosition"] = reader.ReadString();
			break;
		case "OvertimeCost":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OvertimeCost"] = reader.ReadDouble();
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
		case "PercentWorkComplete":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PercentWorkComplete"] = reader.ReadInt32();
			break;
		case "PreLevelingFinish":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PreLevelingFinish"] = reader.ReadDateTime();
			break;
		case "PreLevelingStart":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PreLevelingStart"] = reader.ReadDateTime();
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
		case "ScheduledDuration":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ScheduledDuration"] = reader.ReadString();
			break;
		case "ScheduledDurationTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ScheduledDurationTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "ScheduledFinish":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ScheduledFinish"] = reader.ReadDateTime();
			break;
		case "ScheduledStart":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ScheduledStart"] = reader.ReadDateTime();
			break;
		case "SchedulePerformanceIndex":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SchedulePerformanceIndex"] = reader.ReadDouble();
			break;
		case "ScheduleVariancePercentage":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ScheduleVariancePercentage"] = reader.ReadInt32();
			break;
		case "StartSlack":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["StartSlack"] = reader.ReadString();
			break;
		case "StartSlackTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["StartSlackTimeSpan"] = reader.ReadTimeSpan();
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
		case "SubProject":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("SubProject", SubProject, reader);
			SubProject.FromJson(reader);
			break;
		case "TaskType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TaskType"] = reader.ReadEnum<TaskType>();
			break;
		case "ToCompletePerformanceIndex":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ToCompletePerformanceIndex"] = reader.ReadDouble();
			break;
		case "TotalSlack":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TotalSlack"] = reader.ReadString();
			break;
		case "TotalSlackTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TotalSlackTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "WorkBreakdownStructure":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WorkBreakdownStructure"] = reader.ReadString();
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
