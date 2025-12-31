namespace Microsoft.ProjectServer.Client;

/// <summary>Specifies the project stage requirements in a Project Server workflow, to help determine whether the workflow is ready to leave the stage.</summary>
public enum ReadyToLeaveProjectStageValue
{
	/// <summary>Value=0. The stage is complete; the workflow is ready to leave the project stage.</summary>
	Ready,
	/// <summary>Value=1. The workflow stage is not complete; it requires fields and drivers.</summary>
	RequiresFieldsAndDrivers,
	/// <summary>Value=2. The workflow stage is not complete; it requires drivers.</summary>
	RequiresDrivers,
	/// <summary>Value=3. The workflow stage is not complete; it requires field values.</summary>
	RequiresFields
}
