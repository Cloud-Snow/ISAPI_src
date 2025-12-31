namespace Microsoft.SharePoint.Administration;

/// <summary>Specifies the type of information returned in a usage report for a SharePoint site.</summary>
public enum SPUsageReportType
{
	/// <summary>Indicates URLs of pages that are visited or of pages for lists that are updated. Discussions about a page are counted as hits on that page. </summary>
	url,
	/// <summary>Indicates users who visited the site.</summary>
	user,
	/// <summary>Indicates the operating system used on the client computer. All usage data refers specifically to visits from referring URLs that are external to the site.</summary>
	os,
	/// <summary>Indicates the type of Web browser used to visit the SharePoint site. All usage data refers specifically to visits from referring URLs that are external to the site.</summary>
	browser,
	/// <summary>Indicates external URLs through which users navigated to the SharePoint site.</summary>
	refUrl
}
