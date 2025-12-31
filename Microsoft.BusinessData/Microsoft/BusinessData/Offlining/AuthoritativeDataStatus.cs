namespace Microsoft.BusinessData.Offlining;

/// <summary>Represents the enumeration of the authoritative data status.</summary>
public enum AuthoritativeDataStatus
{
	/// <summary>Indicates the authoritative data is valid and complies with the freshness requirements specified by the relevant cache subscriptions.</summary>
	Fresh,
	/// <summary>Indicates the authoritative data is valid, but is no longer fresh according to at least one cache subscription or the default (global) staleness setting.</summary>
	Stale,
	/// <summary>Indicates the authoritative data was valid at some point, but due to a local operation, it is very likely or true that the state of its data no longer reflects the expected back-end state.</summary>
	Obsolete,
	/// <summary>Indicates the authoritative data is not valid because it was either constructed locally and does not represent the back-end state, or it is internally inconsistent. Invalid is a transient state the system needs to perform initial population of the authoritative row; however, after it is fully populated with back-end data, it never returns to the Invalid status.</summary>
	Invalid
}
