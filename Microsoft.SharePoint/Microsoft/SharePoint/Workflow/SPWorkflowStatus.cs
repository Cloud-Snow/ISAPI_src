namespace Microsoft.SharePoint.Workflow;

/// <summary>The default values for SPWorkflowStatus class workflows.</summary>
public enum SPWorkflowStatus
{
	/// <summary>Workflow has not started.</summary>
	NotStarted = 0,
	/// <summary>Indicates that the workflow encountered an error when it started.</summary>
	FailedOnStart = 1,
	/// <summary>Workflow is currently in progress.</summary>
	InProgress = 2,
	/// <summary>An error occurred during the execution of the workflow.</summary>
	ErrorOccurred = 3,
	/// <summary>Workflow execution was halted by a specified user.</summary>
	StoppedByUser = 4,
	/// <summary>Workflow completed.</summary>
	Completed = 5,
	/// <summary>Indicates that the workflow is being retried after it failed to start.</summary>
	FailedOnStartRetrying = 6,
	/// <summary>Indicates that the workflow is being retried after an initial failure.</summary>
	ErrorOccurredRetrying = 7,
	ViewQueryOverflow = 8,
	Max = 15
}
