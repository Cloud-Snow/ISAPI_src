using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
public enum DropDownModes
{
	/// <summary />
	[Resources("", "", "SearchBox_DDMode2")]
	DisplayScopeDD,
	/// <summary />
	[Resources("", "", "SearchBox_DDMode4")]
	DisplayContextualScopeDD,
	/// <summary />
	[Resources("", "", "SearchBox_DDMode1")]
	HideDD_useDefaultScope,
	/// <summary />
	[Resources("", "", "SearchBox_DDMode1")]
	HideDD_NoScope,
	/// <summary />
	[Resources("", "", "SearchBox_DDMode1")]
	HideScopeDD,
	/// <summary />
	[Resources("", "", "SearchBox_DDMode7")]
	HideScopeDD_DefaultContextual,
	/// <summary />
	[Resources("", "", "SearchBox_DDMode2")]
	ShowDD,
	/// <summary />
	[Resources("", "", "SearchBox_DDMode3")]
	ShowDD_DefaultURL,
	/// <summary />
	[Resources("", "", "SearchBox_DDMode4")]
	ShowDD_DefaultContextual,
	/// <summary />
	[Resources("", "", "SearchBox_DDMode5")]
	ShowDD_NoContextual,
	/// <summary />
	[Resources("", "", "SearchBox_DDMode6")]
	ShowDD_NoContextual_DefaultURL
}
