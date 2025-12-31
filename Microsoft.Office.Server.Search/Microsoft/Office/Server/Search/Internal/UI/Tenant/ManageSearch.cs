using System;
using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI.Tenant;

public class ManageSearch : LayoutsPageBase
{
	protected SPLinkButton ManageAuthPagesLink;

	public bool IsSPFSKU => Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU();

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		SPContext current = SPContext.Current;
		if (current == null)
		{
			throw new InvalidOperationException();
		}
		if (current.SiteSubscription == null || null == SPContext.Current.Site.SiteSubscription.Id)
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "TenantAdminNoSiteSubscription"));
		}
		if (SPAdministrationSiteType.TenantAdministration != current.Site.AdministrationSiteType)
		{
			throw new SPException(SPResource.GetString("NonTenantAdministrationSite"));
		}
	}
}
