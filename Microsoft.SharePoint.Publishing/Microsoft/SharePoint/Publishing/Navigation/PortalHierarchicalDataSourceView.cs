using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Navigation;

/// <summary>Represents the HierarchicalDataSourceView used by the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapDataSource" /> class.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PortalHierarchicalDataSourceView : HierarchicalDataSourceView
{
	private PortalSiteMapDataSource owner;

	private SiteMapHierarchicalDataSourceView inner;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalHierarchicalDataSourceView" /> object.</summary>
	/// <param name="owner">A <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapDataSource" /> object representing the owner.</param>
	/// <param name="inner">An object representing the inner connection.</param>
	public PortalHierarchicalDataSourceView(PortalSiteMapDataSource owner, SiteMapHierarchicalDataSourceView inner)
	{
		this.owner = owner;
		this.inner = inner;
	}

	/// <summary>Passes through to inner, performs custom node trimming.</summary>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public override IHierarchicalEnumerable Select()
	{
		return new PortalHierarchicalEnumerable(owner, null, inner.Select());
	}
}
