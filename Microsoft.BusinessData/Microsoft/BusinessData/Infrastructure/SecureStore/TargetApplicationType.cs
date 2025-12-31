namespace Microsoft.BusinessData.Infrastructure.SecureStore;

/// <summary>Represents the enumeration of the target application types supported by the SecureStore class.</summary>
public enum TargetApplicationType
{
	/// <summary>Specifies the individual application.</summary>
	Individual,
	/// <summary>Specifies the group application.</summary>
	Group,
	/// <summary>Specifies the individual application with ticketing.</summary>
	IndividualWithTicketing,
	/// <summary>Specifies the Group application with ticketing.</summary>
	GroupWithTicketing,
	/// <summary>Specifies a restricted individual application.</summary>
	RestrictedIndividual,
	/// <summary>Specifies a restricted group application.</summary>
	RestrictedGroup
}
