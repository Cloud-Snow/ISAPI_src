namespace Microsoft.ProjectServer.Client;

/// <summary>The Project Server queue job state specifies the status of a queue job.</summary>
public enum JobState
{
	/// <summary>Value=0. The queue job is unknown.</summary>
	Unknown,
	/// <summary>Value=1. The queue job is ready for processing.</summary>
	ReadyForProcessing,
	/// <summary>Value=2. The message sent to the queue is incomplete.</summary>
	SendIncomplete,
	/// <summary>Value=3. The queue job is processing.</summary>
	Processing,
	/// <summary>Value=4. The queue job completed successfully.</summary>
	Success,
	/// <summary>Value=5. The queue job failed. Unfinished jobs with the same correlation are blocked.</summary>
	Failed,
	/// <summary>Value=6. The queue job failed. Unfinished jobs with the same correlation are not blocked.</summary>
	FailedNotBlocking,
	/// <summary>Value=7. The queue job processing is deferred.</summary>
	ProcessingDeferred,
	/// <summary>Value=8. The queue job correlation is blocked; the job is not processed.</summary>
	CorrelationBlocked,
	/// <summary>Value=9. The queue job is canceled.</summary>
	Canceled,
	/// <summary>Value=10. The queue job is on hold.</summary>
	OnHold,
	/// <summary>Value=11. The queue job is sleeping.</summary>
	Sleeping,
	/// <summary>Value=12. The queue job is ready for launch.</summary>
	ReadyForLaunch,
	/// <summary>Value=13. This is the last state of the queue job (internal use only).</summary>
	LastState
}
