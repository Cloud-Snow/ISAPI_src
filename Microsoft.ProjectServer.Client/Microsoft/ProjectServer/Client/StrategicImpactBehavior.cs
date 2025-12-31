namespace Microsoft.ProjectServer.Client;

/// <summary>Specifies how strategic impact values behave in a Project Server workflow stage.</summary>
public enum StrategicImpactBehavior
{
	/// <summary>Value=-1. The strategic impact is not specified in the stage.</summary>
	NotSpecified,
	/// <summary>Value = 0. The strategic impact values are read-only.</summary>
	ReadOnly,
	/// <summary>Value = 1. The strategic impact values are read/write.</summary>
	ReadWrite,
	/// <summary>Value = 2. The strategic impact values are required.</summary>
	Required
}
