namespace Microsoft.SharePoint;

/// <summary>Specifies copy-specific error codes.</summary>
public enum SPCopyErrorCode
{
	/// <summary>The copy operation has completed without errors.</summary>
	Success,
	/// <summary>An unknown error has occurred.</summary>
	Unknown,
	/// <summary>The target file is being overwritten.  </summary>
	SourceAndTargetSame,
	/// <summary>The target file is checked out and cannot be overwritten.</summary>
	TargetCheckedOut,
	/// <summary>The target folder does not exist.</summary>
	TargetDoesNotExist,
	/// <summary>The source file does not exist.  </summary>
	SourceDoesNotExist
}
