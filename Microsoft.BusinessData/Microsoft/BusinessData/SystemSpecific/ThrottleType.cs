namespace Microsoft.BusinessData.SystemSpecific;

/// <summary>Specifies the type of throttling to perform on a <see cref="T:Microsoft.BusinessData.SystemSpecific.ThrottleScope" /> object.</summary>
public enum ThrottleType
{
	/// <summary>No throttling is done. (=0)</summary>
	None,
	/// <summary>Throttling is based on the number of items that are returned from the external system. (=1)</summary>
	Items,
	/// <summary>Throttling is based on the amount of data that is returned from the external system. (=2)</summary>
	Size,
	/// <summary>Throttling is based on the number of connections that are opened to the external system. (=3)</summary>
	Connections,
	/// <summary />
	Timeout,
	MetadataSize,
	ModelSize,
	MaxNumberOfModels
}
