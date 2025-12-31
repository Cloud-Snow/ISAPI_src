using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.ProjectResource", ServerTypeId = "{2faf36df-9f78-4e6a-8438-d01689d9600d}")]
public class ProjectResource : ClientObject
{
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
	public string ActualCostWorkPerformed
	{
		get
		{
			CheckUninitializedProperty("ActualCostWorkPerformed");
			return (string)base.ObjectData.Properties["ActualCostWorkPerformed"];
		}
	}

	[Remote]
	public TimeSpan ActualCostWorkPerformedTimeSpan
	{
		get
		{
			CheckUninitializedProperty("ActualCostWorkPerformedTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["ActualCostWorkPerformedTimeSpan"];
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
	public DateTime AvailableFrom
	{
		get
		{
			CheckUninitializedProperty("AvailableFrom");
			return (DateTime)base.ObjectData.Properties["AvailableFrom"];
		}
	}

	[Remote]
	public DateTime AvailableTo
	{
		get
		{
			CheckUninitializedProperty("AvailableTo");
			return (DateTime)base.ObjectData.Properties["AvailableTo"];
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
	public double BudetCostWorkPerformed
	{
		get
		{
			CheckUninitializedProperty("BudetCostWorkPerformed");
			return (double)base.ObjectData.Properties["BudetCostWorkPerformed"];
		}
	}

	[Remote]
	public double BudgetedCost
	{
		get
		{
			CheckUninitializedProperty("BudgetedCost");
			return (double)base.ObjectData.Properties["BudgetedCost"];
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
	public EnterpriseResource EnterpriseResource
	{
		get
		{
			EnterpriseResource enterpriseResource;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("EnterpriseResource", out var value))
			{
				enterpriseResource = (EnterpriseResource)value;
			}
			else
			{
				enterpriseResource = new EnterpriseResource(base.Context, new ObjectPathProperty(base.Context, base.Path, "EnterpriseResource"));
				base.ObjectData.ClientObjectProperties["EnterpriseResource"] = enterpriseResource;
			}
			return enterpriseResource;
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
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public bool IsBudgeted
	{
		get
		{
			CheckUninitializedProperty("IsBudgeted");
			return (bool)base.ObjectData.Properties["IsBudgeted"];
		}
	}

	[Remote]
	public bool IsGenericResource
	{
		get
		{
			CheckUninitializedProperty("IsGenericResource");
			return (bool)base.ObjectData.Properties["IsGenericResource"];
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
	public string PeakWork
	{
		get
		{
			CheckUninitializedProperty("PeakWork");
			return (string)base.ObjectData.Properties["PeakWork"];
		}
	}

	[Remote]
	public TimeSpan PeakWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("PeakWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["PeakWorkTimeSpan"];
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
	public double ScheduleCostVariance
	{
		get
		{
			CheckUninitializedProperty("ScheduleCostVariance");
			return (double)base.ObjectData.Properties["ScheduleCostVariance"];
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
	public ProjectResource(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ActualCost":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualCost"] = reader.ReadDouble();
			break;
		case "ActualCostWorkPerformed":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualCostWorkPerformed"] = reader.ReadString();
			break;
		case "ActualCostWorkPerformedTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualCostWorkPerformedTimeSpan"] = reader.ReadTimeSpan();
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
		case "AvailableFrom":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AvailableFrom"] = reader.ReadDateTime();
			break;
		case "AvailableTo":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AvailableTo"] = reader.ReadDateTime();
			break;
		case "BaselineCost":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BaselineCost"] = reader.ReadDouble();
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
		case "BudetCostWorkPerformed":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BudetCostWorkPerformed"] = reader.ReadDouble();
			break;
		case "BudgetedCost":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BudgetedCost"] = reader.ReadDouble();
			break;
		case "BudgetedCostWorkScheduled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BudgetedCostWorkScheduled"] = reader.ReadDouble();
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
		case "EnterpriseResource":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("EnterpriseResource", EnterpriseResource, reader);
			EnterpriseResource.FromJson(reader);
			break;
		case "Finish":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Finish"] = reader.ReadDateTime();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "IsBudgeted":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsBudgeted"] = reader.ReadBoolean();
			break;
		case "IsGenericResource":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsGenericResource"] = reader.ReadBoolean();
			break;
		case "IsOverAllocated":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsOverAllocated"] = reader.ReadBoolean();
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
		case "PeakWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PeakWork"] = reader.ReadString();
			break;
		case "PeakWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PeakWorkTimeSpan"] = reader.ReadTimeSpan();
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
