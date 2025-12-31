namespace Microsoft.ProjectServer.Client;

/// <summary>Specifies the status of the project stage in a Project Server workflow.</summary>
public enum UpdateProjectStageStatusFieldValue
{
	/// <summary>Value=0. The workflow stage status field is empty.</summary>
	None,
	/// <summary>Value=1. The workflow stage is waiting for input.</summary>
	WaitingForInput,
	/// <summary>Value=2. The workflow stage is waiting for approval.</summary>
	WaitingForApproval,
	/// <summary>Value=3. The workflow stage is processing.</summary>
	WorkflowProcessing
}
