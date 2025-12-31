using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.WebControls;

public enum QueryLanguage
{
	/// <summary />
	[Resources("", "", "DualChineseSearch_BROWSER_TEXT")]
	ByBrowser,
	/// <summary />
	[Resources("", "", "DualChineseSearch_TRADITIONAL_CHINESE")]
	TraditionalChinese,
	/// <summary />
	[Resources("", "", "DualChineseSearch_SIMPLIFIED_CHINESE")]
	SimplifiedChinese
}
