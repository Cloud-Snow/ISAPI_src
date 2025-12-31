using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class SearchEnterpriseWebPartsFeatureReceiver : SPFeatureReceiver
{
	private static readonly string[] OldWebparts = new string[1] { "cbs_catalog.webpart" };

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		if (properties.Feature.Parent is SPSite { SiteSubscription: var siteSubscription } sPSite)
		{
			if (siteSubscription == null)
			{
				SPSite.InvalidateCacheEntry(new Uri(sPSite.Url), sPSite.ID);
				using SPSite sPSite2 = new SPSite(sPSite.Url);
				siteSubscription = sPSite2.SiteSubscription;
			}
			if (siteSubscription == null || SPTenantAdmin.CheckTenantLicenses(sPSite.SiteSubscription, "SPO_Enterprise") || !Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo())
			{
				ULS.SendTraceTag(4223944u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Proceeding with SearchDrivenContent feature activation. subscription is null: " + (siteSubscription == null));
				base.FeatureActivated(properties);
			}
			else
			{
				ULS.SendTraceTag(4223945u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Not activating SearchDrivenContent because the site isn't licensed.");
				sPSite.Features.Remove(properties.Definition.Id);
			}
			return;
		}
		ULS.SendTraceTag(4223946u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Not activating SearchDrivenContent because the site object is null.");
		throw new Exception("Failed to find SPSite object");
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		if (string.Equals(upgradeActionName, "RemoveOldWebparts", StringComparison.Ordinal))
		{
			_ = properties.Feature.Parent;
			SPLog instance = SPLog.GetInstance(typeof(Microsoft.Office.Server.Search.Administration.SearchEnterpriseWebPartsFeatureReceiver));
			instance.Info("SearchEnterpriseWebPartsFeatureReceiver removing catalog web part.");
			try
			{
				Microsoft.Office.Server.Search.Administration.SearchWebPartsFeatureReceiver.RemoveWebparts(properties, OldWebparts);
				instance.Info("SearchEnterpriseWebPartsFeatureReceiver finished removing catalog web part.");
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2471109u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Upgrade failed: {0}", ex);
				instance.Error("SearchEnterpriseWebPartsFeatureReceiver failed to remove catalog web part: {0}.", ex);
				throw;
			}
		}
	}
}
