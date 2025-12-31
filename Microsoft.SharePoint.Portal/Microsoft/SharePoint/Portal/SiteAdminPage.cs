using System.Security.Permissions;

namespace Microsoft.SharePoint.Portal;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SiteAdminPage : SiteAdminPageNoBrowserCheck
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public SiteAdminPage()
	{
	}
}
