namespace Microsoft.SharePoint.Administration;

/// <summary>Values for the lock type of a job definition.</summary>
public enum SPJobLockType
{
	/// <summary>No locks</summary>
	None,
	/// <summary>Locks the content database before processing.</summary>
	ContentDatabase,
	/// <summary>Locks the job to prevent it from running on more than one machine.</summary>
	Job
}
