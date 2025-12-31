using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
public enum DropDownModesEx
{
	/// <summary />
	[Resources("", "", "SearchBox_DDMode7")]
	HideScopeDD_DefaultContextual,
	/// <summary>..</summary>
	[Resources("", "", "SearchBox_DDMode1")]
	HideScopeDD,
	/// <summary>..</summary>
	[Resources("", "", "SearchBox_DDMode2")]
	ShowDD,
	/// <summary>..</summary>
	[Resources("", "", "SearchBox_DDMode3")]
	ShowDD_DefaultURL,
	/// <summary>..</summary>
	[Resources("", "", "SearchBox_DDMode4")]
	ShowDD_DefaultContextual,
	/// <summary>..</summary>
	[Resources("", "", "SearchBox_DDMode5")]
	ShowDD_NoContextual,
	/// <summary>..</summary>
	[Resources("", "", "SearchBox_DDMode6")]
	ShowDD_NoContextual_DefaultURL
}
