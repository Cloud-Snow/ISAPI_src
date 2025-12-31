using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Navigation;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PortalSiteMapDataSourceSwitch : PortalSiteMapDataSource
{
	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapDataSourceSwitch" /> object.</summary>
	public PortalSiteMapDataSourceSwitch()
	{
	}
}
