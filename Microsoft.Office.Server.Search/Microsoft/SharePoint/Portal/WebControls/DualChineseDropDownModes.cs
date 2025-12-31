using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

public enum DualChineseDropDownModes
{
	/// <summary />
	[Resources("", "", "DualChinese_SearchWP_DDScope_Both")]
	BothChinese,
	/// <summary />
	[Resources("", "", "DualChinese_SearchWP_DDScope_TC")]
	TraditionalChinese,
	/// <summary />
	[Resources("", "", "DualChinese_SearchWP_DDSCope_SC")]
	SimplifiedChinese
}
