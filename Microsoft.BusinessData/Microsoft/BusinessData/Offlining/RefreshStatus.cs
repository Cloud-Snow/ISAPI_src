namespace Microsoft.BusinessData.Offlining;

/// <summary>Represents an enumeration that describes the refresh status.</summary>
public enum RefreshStatus
{
	/// <summary>Specifies that the refresh succeeded.</summary>
	Succeeded,
	/// <summary>Specifies that the refresh is in progress.</summary>
	InProgress,
	/// <summary>Specifies that the refresh failed.</summary>
	Failed,
	/// <summary>Specifies that the refresh status is unknown.</summary>
	Unknown
}
