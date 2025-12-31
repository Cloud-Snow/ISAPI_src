using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.Workflow;

/// <summary>Provides values that enable you to filter workflow or workflow task collections based on to whom those workflows or tasks are assigned.</summary>
[SubsetCallableType]
public enum SPWorkflowAssignedToFilter
{
	None,
	CurrentUserAndGroups
}
