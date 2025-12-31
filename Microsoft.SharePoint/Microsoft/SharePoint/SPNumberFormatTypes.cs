using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the number of decimal places to use in number and currency fields.</summary>
[SubsetCallableType]
public enum SPNumberFormatTypes
{
	/// <summary>Default setting, which is 2 decimal places.</summary>
	Automatic = -1,
	/// <summary>No decimals are used.</summary>
	NoDecimal,
	/// <summary>1 decimal place.</summary>
	OneDecimal,
	/// <summary>2 decimal places.</summary>
	TwoDecimals,
	/// <summary>3 decimal places.</summary>
	ThreeDecimals,
	/// <summary>4 decimal places.</summary>
	FourDecimals,
	/// <summary>5 decimal places.</summary>
	FiveDecimals
}
