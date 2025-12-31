using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Publishing.Internal;

namespace Microsoft.SharePoint.Portal;

internal sealed class PremiumSiteFeatureReceiver : SPFeatureReceiver
{
	public override void FeatureActivated(SPFeatureReceiverProperties receiverProperties)
	{
		CommonUtilities.ConfirmNotNull(receiverProperties, "receiverProperties");
		CommonUtilities.ConfirmNotNull(receiverProperties.Feature, "receiverProperties.Feature");
		SPSite currentSite = receiverProperties.Feature.Parent as SPSite;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			ActivateSearchDrivenContentIfApplicable(currentSite);
		});
	}

	private static void ActivateSearchDrivenContentIfApplicable(SPSite site)
	{
		CommonUtilities.ConfirmNotNull(site, "site");
		ULS.SendTraceTag(1974611u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Medium, "Try activating SearchDrivenContent Feature on Site at '{0}'.", site.Url);
		try
		{
			if (site != null && site.WebApplication != null && site.WebApplication.Farm != null && site.WebApplication.Farm.FeatureDefinitions[SearchFeatureIds.SearchDrivenContent] != null)
			{
				try
				{
					CommonUtilities.ActivateFeature(site.Features, SearchFeatureIds.SearchDrivenContent, "search");
					ULS.SendTraceTag(1974612u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Medium, "SearchDrivenContent Feature activated on Site at '{0}'.", site.Url);
					return;
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1974613u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Unexpected, "PremiumSite could not activate SearchDrivenContent.  Site {0}, Error was {1}.", site.ID, ex.Message);
					return;
				}
			}
			ULS.SendTraceTag(1974614u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Verbose, "PremiumSite could not activate SearchDrivenContent. FeatureDefinition not on the farm.");
		}
		catch (UnauthorizedAccessException)
		{
			ULS.SendTraceTag(1974615u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "PremiumSite Feature unable to activate SearchDrivenContent. The web application was inaccessible.");
		}
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties receiverProperties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		CommonUtilities.ConfirmNotNull(receiverProperties, "receiverProperties");
		if (string.Equals(upgradeActionName, "V14ToV15Upgrade", StringComparison.Ordinal))
		{
			ULS.SendTraceTag(2160464u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "Begin V14 to V15 upgrade for Premium site feature");
			SPSite currentSite = receiverProperties.Feature.Parent as SPSite;
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				ActivateSearchDrivenContentIfApplicable(currentSite);
			});
			ULS.SendTraceTag(2160465u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "End V14 to V15 upgrade for Premium site feature");
		}
	}
}
