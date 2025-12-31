using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class SearchTaxonomyRefinementWebPartsFeatureReceiver : SPFeatureReceiver
{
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
			if (siteSubscription == null || SPTenantAdmin.CheckTenantLicenses(siteSubscription, "SPO_Enterprise"))
			{
				ULS.SendTraceTag(5854663u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Proceeding with SearchTaxonomyRefinementWebParts feature activation. subscription is null: " + (siteSubscription == null));
				base.FeatureActivated(properties);
			}
			else
			{
				ULS.SendTraceTag(5854664u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Not activating SearchTaxonomyRefinementWebParts because the site isn't licensed.");
				sPSite.Features.Remove(properties.Definition.Id);
			}
			return;
		}
		ULS.SendTraceTag(5854665u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Not activating SearchTaxonomyRefinementWebParts because the site object is null.");
		throw new Exception("Failed to find SPSite object");
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		if (string.IsNullOrEmpty(upgradeActionName))
		{
			throw new ArgumentNullException("upgradeActionName");
		}
		ULS.SendTraceTag(1951832u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchTaxonomyRefinementWebPartsFeatureReceiver FeatureUpgrading: start for {0}", upgradeActionName);
		try
		{
			if (string.Equals(upgradeActionName, "SyncTemplates", StringComparison.Ordinal))
			{
				Microsoft.Office.Server.Search.Administration.SearchTemplatesUtility.ReprovisionDisplayTemplateFilesForFeature(properties, parameters, removeOnlyIfGhosted: true);
			}
			else
			{
				ULS.SendTraceTag(1951833u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "SearchTaxonomyRefinementWebPartsFeatureReceiver FeatureUpgrading: no action found matching {0}", upgradeActionName);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1951834u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "SearchTaxonomyRefinementWebPartsFeatureReceiver FeatureUpgrading: failed for {0} with: {1}", upgradeActionName, ex);
		}
		ULS.SendTraceTag(1951835u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchTaxonomyRefinementWebPartsFeatureReceiver FeatureUpgrading: end for {0}", upgradeActionName);
	}
}
