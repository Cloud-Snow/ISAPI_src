using System;

namespace Microsoft.SharePoint.Administration.SPOnlineProvisioning;

internal interface IAsyncTenantWorkItem
{
	TenantWorkItemWrapper GetAsyncWorkItem(Guid workItemID);

	TenantWorkItemWrapper SetAsyncWorkItemStatus(Guid workItemID, WorkflowStatus status);

	Guid ScheduleWorkflowExecution(Guid workflowType, string serializedTextPayload);
}
