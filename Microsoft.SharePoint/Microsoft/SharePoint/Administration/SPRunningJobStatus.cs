namespace Microsoft.SharePoint.Administration;

/// <summary>Contains values that specify the status of a solution deployment job.</summary>
public enum SPRunningJobStatus
{
	/// <summary>The deployment job has been scheduled to run.</summary>
	Scheduled,
	/// <summary>The job is still running.</summary>
	Initialized,
	/// <summary>The job has completed successfully.</summary>
	Succeeded,
	/// <summary>The job has failed on at least one server.</summary>
	Failed,
	/// <summary>Specifies that on failure the job will attempt to restart.</summary>
	Retry,
	/// <summary>The deployment job was discontinued. Consult deployment logs for more information.</summary>
	Aborted,
	Pausing,
	Paused
}
