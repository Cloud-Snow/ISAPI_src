using System;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.DLC.Upgrade;

[TargetSchemaVersion("15.0.1.0")]
internal class ActivateRMTenantAdminSiteAction : DlcSiteAction
{
	public override string Description => "Activate Records Management link in tenant administration.";

	protected override bool ShouldUpgrade()
	{
		if (base.Site != null)
		{
			return base.Site.AdministrationSiteType == SPAdministrationSiteType.TenantAdministration;
		}
		return false;
	}

	protected override void Upgrade(SPSite site)
	{
		if (site == null)
		{
			return;
		}
		try
		{
			ActivateFeature(site.RootWeb.Features, DlcFeatureIds.RMTenantAdmin, force: false);
		}
		catch (Exception ex)
		{
			base.Log.ErrorTag(2467488u, "ERROR - Failed to run ActivateRMTenantAdminSiteAction.Upgrade for SPSite (" + site.Url + "), the following error occured: " + ex.Message + " at: " + ex.StackTrace);
		}
	}
}
