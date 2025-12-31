using System;
using System.Collections.Generic;
using System.Data;

namespace Microsoft.SharePoint.Administration.SPOnlineProvisioning;

public class TenantWorkItemWrapper
{
	public const string ContentDBWorkItemsQueryFormat = "\r\n            select \r\n                    Id, \r\n                    cast(itemguid as uniqueidentifier) as CompanyID, \r\n                    SiteId,\r\n                    ProcessMachineId as WorkflowType, \r\n                    Created, \r\n                    DeliveryDate, \r\n                    InternalState,\r\n                    TextPayload\r\n            from {0}.dbo.ScheduledWorkItems with (nolock)\r\n            where type='06E31D1B-1BAD-4811-AFF4-297D51A229BA' ";

	public const string WorkItemIDColumnName = "Id";

	public const string CompanyIDColumnName = "CompanyID";

	public const string CreatedColumnName = "Created";

	public const string DeliveryDateColumnName = "DeliveryDate";

	public const string WorkflowTypeColumnName = "WorkflowType";

	public const string StateColumnName = "InternalState";

	public const string TextPayloadColumnName = "TextPayload";

	public Guid WorkItemID { get; private set; }

	public Guid CompanyID { get; private set; }

	public DateTime Created { get; private set; }

	public DateTime DeliveryDate { get; private set; }

	public WorkflowType WorkflowType { get; private set; }

	public int RetryCount { get; private set; }

	public int FailoverCount { get; private set; }

	public List<TaskType> FailedTasks { get; private set; }

	public List<TaskType> CompletedTasks { get; private set; }

	public WorkflowStatus Status { get; private set; }

	public SPWorkItemStatus State { get; private set; }

	public string MachineName { get; private set; }

	public DateTime LastTaskFinished { get; private set; }

	public string LastError { get; private set; }

	public string Subject { get; private set; }

	public string AcceptingMachineName { get; private set; }

	public DateTime LastExecutionStartTime { get; private set; }

	public string RescheduleReason { get; private set; }

	public TenantWorkItemWrapper()
	{
	}

	public TenantWorkItemWrapper(SPWorkItem workItem)
	{
		WorkItemID = workItem.Id;
		CompanyID = workItem.ItemGuid;
		Created = workItem.Created;
		DeliveryDate = workItem.DeliveryDate;
		WorkflowType = SPTenantWorkManager.GetTenantWorkflowType(workItem.SubType);
		WorkflowState workflowState = WorkflowState.Deserialize(workItem.TextPayload);
		RetryCount = workflowState.RetryCount;
		FailoverCount = workflowState.FailoverCount;
		FailedTasks = workflowState.FailedTasks;
		CompletedTasks = workflowState.CompletedTasks;
		Status = workflowState.Status;
		MachineName = workflowState.MachineName;
		LastTaskFinished = workflowState.LastTaskFinished;
		LastError = workflowState.LastError;
		State = workItem.InternalState;
		Subject = string.Empty;
		if (SPTenantWorkflow.IsSiteCollectionWorkItem(workItem.SubType))
		{
			Subject = SPTenantWorkflow.GetAsyncSiteCollectionWorkItemSiteUrl(workItem.SubType, workItem.TextPayload);
		}
		AcceptingMachineName = workflowState.AcceptingMachineName;
		LastExecutionStartTime = workflowState.LastExecutionStartTime;
		RescheduleReason = workflowState.RescheduleReason;
	}

	public TenantWorkItemWrapper(DataRow workItem)
	{
		if (workItem == null)
		{
			throw new ArgumentNullException("workItem");
		}
		if (workItem["Id"] != null && !workItem.IsNull("Id"))
		{
			WorkItemID = (Guid)workItem["Id"];
		}
		if (workItem["CompanyID"] != null && !workItem.IsNull("CompanyID"))
		{
			CompanyID = (Guid)workItem["CompanyID"];
		}
		if (workItem["WorkflowType"] != null && !workItem.IsNull("WorkflowType"))
		{
			WorkflowType = SPTenantWorkManager.GetTenantWorkflowType((Guid)workItem["WorkflowType"]);
		}
		if (workItem["Created"] != null && !workItem.IsNull("Created"))
		{
			Created = (DateTime)workItem["Created"];
		}
		if (workItem["DeliveryDate"] != null && !workItem.IsNull("DeliveryDate"))
		{
			DeliveryDate = (DateTime)workItem["DeliveryDate"];
		}
		if (workItem["InternalState"] != null && !workItem.IsNull("InternalState"))
		{
			State = (SPWorkItemStatus)workItem["InternalState"];
		}
		if (workItem["TextPayload"] != null && !workItem.IsNull("TextPayload"))
		{
			string text = (string)workItem["TextPayload"];
			WorkflowState workflowState = WorkflowState.Deserialize(text);
			RetryCount = workflowState.RetryCount;
			FailoverCount = workflowState.FailoverCount;
			FailedTasks = workflowState.FailedTasks;
			CompletedTasks = workflowState.CompletedTasks;
			MachineName = workflowState.MachineName;
			LastTaskFinished = workflowState.LastTaskFinished;
			LastError = workflowState.LastError;
			Status = workflowState.Status;
			Guid guid = (Guid)workItem["WorkflowType"];
			Subject = string.Empty;
			if (SPTenantWorkflow.IsSiteCollectionWorkItem(guid))
			{
				Subject = SPTenantWorkflow.GetAsyncSiteCollectionWorkItemSiteUrl(guid, text);
			}
			AcceptingMachineName = workflowState.AcceptingMachineName;
			LastExecutionStartTime = workflowState.LastExecutionStartTime;
			RescheduleReason = workflowState.RescheduleReason;
		}
	}
}
