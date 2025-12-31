namespace Microsoft.ProjectServer.Client;

/// <summary>Specifies whether the task type in a project is fixed units, fixed work, or fixed duration.</summary>
public enum TaskType
{
	/// <summary>Value=0. The task is fixed units. This is the default task type.</summary>
	FixedUnits = 0,
	/// <summary>Value=1. The task is fixed duration.</summary>
	FixedDuration = 1,
	/// <summary>Value=2. The task is fixed work.</summary>
	FixedWork = 2,
	/// <summary>Value=1000. The task is a placeholder; for internal use only.</summary>
	Dummy = 1000
}
