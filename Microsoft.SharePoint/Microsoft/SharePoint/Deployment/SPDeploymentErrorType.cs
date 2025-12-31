namespace Microsoft.SharePoint.Deployment;

/// <summary>Enumerates the constant values that represent the error type for the <see cref="P:Microsoft.SharePoint.Deployment.SPDeploymentErrorEventArgs.Status" /> property.</summary>
public enum SPDeploymentErrorType
{
	/// <summary>Error that caused the  application failure.</summary>
	FatalError = -1,
	/// <summary>Nonfatal error.</summary>
	Error,
	/// <summary>Nonfatal application error that produces a warning. </summary>
	Warning,
	/// <summary>Nonfatal error for which information is available.</summary>
	Information
}
