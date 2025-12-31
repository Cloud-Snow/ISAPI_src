using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class SearchTaxonomyRefinementWebPartsHtmlFeatureReceiver : SPFeatureReceiver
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
				ULS.SendTraceTag(5854666u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Proceeding with SearchTaxonomyRefinementWebPartsHtml feature activation. subscription is null: " + (siteSubscription == null));
				base.FeatureActivated(properties);
			}
			else
			{
				ULS.SendTraceTag(5854667u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Not activating SearchTaxonomyRefinementWebPartsHtml because the site isn't licensed.");
				sPSite.Features.Remove(properties.Definition.Id);
			}
			return;
		}
		ULS.SendTraceTag(5854668u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Not activating SearchTaxonomyRefinementWebPartsHtml because the site object is null.");
		throw new Exception("Failed to find SPSite object");
	}
}
