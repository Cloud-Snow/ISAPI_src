using System;

namespace Microsoft.SharePoint.Administration.SPOnlineProvisioning;

[Serializable]
public class SyncWorkflowItem
{
	public Guid SyncWorkflowType { get; set; }

	public string SyncWorkflowSubType { get; set; }

	public Guid WorkItemId { get; set; }

	public DateTime Created { get; set; }

	public string WorkflowState { get; set; }

	public string LastError { get; set; }

	public int Id { get; set; }

	public bool NoRetry { get; set; }
}
