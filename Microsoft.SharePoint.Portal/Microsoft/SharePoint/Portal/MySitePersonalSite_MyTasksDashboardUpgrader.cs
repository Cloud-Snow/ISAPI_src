using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Portal.UserProfiles;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class MySitePersonalSite_MyTasksDashboardUpgrader : MySiteUpgraderBase
{
	private static Guid _MyTasksDashboardFeatureGuid = new Guid("89D1184C-8191-4303-A430-7A24291531C9");

	internal void MySite_MyTasksDashboardUpgrade(SPSite site)
	{
		base.Log.InfoTag(2467976u, "Begin MySite_MyTasksDashboardUpgrade() [SPSite Url=" + site.RootWeb.Url + "]");
		foreach (SPWeb allWeb in site.AllWebs)
		{
			if (allWeb.WebTemplateId == MySiteConstants.MySitePersonalWebTemplateId)
			{
				base.Log.InfoTag(2467977u, "Begin MySite_MyTasksDashboardUpgrade() [SPWeb Url=" + allWeb.Url + "]");
				try
				{
					AddMyTasksDashboardFeature(allWeb);
					allWeb.Update();
				}
				finally
				{
					allWeb.Close();
				}
				base.Log.InfoTag(2467978u, "End MySite_MyTasksDashboardUpgrade() [SPWeb Url=" + allWeb.Url + "]");
			}
		}
		base.Log.InfoTag(2467979u, "End MySite_MyTasksDashboardUpgrade() [SPSite Url=" + site.RootWeb.Url + "]");
	}

	private void AddMyTasksDashboardFeature(SPWeb web)
	{
		ReactivateFeature(web.Features, _MyTasksDashboardFeatureGuid, addIfMissing: true);
	}
}
