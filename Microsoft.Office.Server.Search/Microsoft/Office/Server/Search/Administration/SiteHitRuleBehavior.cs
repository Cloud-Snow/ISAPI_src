using System.Runtime.InteropServices;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Defines the site hit rule types. </summary>
[Guid("0CC5CF12-4951-458c-808C-BD3189D51DA4")]
public enum SiteHitRuleBehavior
{
	/// <summary>The site hit rule applies to the number of simultaneous connections allowed.</summary>
	SimultaneousRequests,
	/// <summary>The site hit rule applies to the time interval between sequential requests.</summary>
	DelayBetweenRequests
}
