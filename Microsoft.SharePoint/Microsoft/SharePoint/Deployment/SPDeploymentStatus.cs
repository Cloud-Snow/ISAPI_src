namespace Microsoft.SharePoint.Deployment;

/// <summary>Enumerates the constant values representing the status for the <see cref="P:Microsoft.SharePoint.Deployment.SPDeploymentEventArgs.Status" /> property.</summary>
public enum SPDeploymentStatus
{
	/// <summary>The operation is in an unknown and unhandled state.</summary>
	Unknown = 0,
	/// <summary>The operation has started.</summary>
	Started = 1,
	/// <summary>The operation is in progress.</summary>
	InProgress = 2,
	/// <summary>The operation is presently compressing data files.</summary>
	Compressing = 4,
	/// <summary>The operation is presently decompressing data files.</summary>
	Uncompressing = 5,
	/// <summary>The operation is completed.</summary>
	Completed = 6,
	/// <summary>The operation is cancelled.</summary>
	Canceled = 7,
	FinalFixup = 10
}
