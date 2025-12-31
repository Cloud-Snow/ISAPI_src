namespace Microsoft.SharePoint.Publishing.Administration;

/// <summary>Enumerates possible status values for the content deployment job.</summary>
public enum ContentDeploymentJobStatus
{
	/// <summary>Indicates that the job status is not available.</summary>
	NotAvailable,
	/// <summary>Indicates that the content deployment job succeeded.</summary>
	Success,
	/// <summary>Indicates that the content deployment job failed.</summary>
	Failure,
	/// <summary>Indicates that the job has been cancelled.</summary>
	Cancelled,
	/// <summary>Indicates that the job export phase is in progress.</summary>
	ExportInProgress,
	/// <summary>Indicates that the job transfer is in progress.</summary>
	TransferInProgress,
	/// <summary>Indicates that the job import phase is in progress.</summary>
	ImportInProgress,
	/// <summary>Indicates that the test job succeeded.</summary>
	TestSuccess,
	/// <summary>Indicates that the test job failed.</summary>
	TestFailure,
	/// <summary>Indicates that the test job is in export phase.</summary>
	TestExporting,
	/// <summary>Indicates that the content deployment job is preparing to run.</summary>
	Preparing,
	/// <summary>Represents a request to cancel a job that is currently running.</summary>
	CancelInProgress,
	/// <summary>Indicates that the import job is preparing to run.</summary>
	ImportPreparing,
	/// <summary>Indicates that the import job has timed out.</summary>
	ImportTimedOut
}
