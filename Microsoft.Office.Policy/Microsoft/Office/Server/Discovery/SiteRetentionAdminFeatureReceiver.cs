using System;
using Microsoft.Office.CompliancePolicy.SharePoint;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Discovery;

internal class SiteRetentionAdminFeatureReceiver : SPFeatureReceiver
{
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		if (properties != null && properties.Feature != null)
		{
			SPSite sPSite = (SPSite)properties.Feature.Parent;
			if (!SPComplianceUtility.IsSiteLevelPolicyFlightEnabled(sPSite))
			{
				throw new InvalidOperationException("Cannot activate feature: SiteLevelPolicyFlight is not enabled");
			}
			if (SPComplianceUtility.GetPolicyCenterUrl(sPSite.RootWeb) == null)
			{
				throw new InvalidOperationException("Cannot activate feature: Policy center not found for: " + sPSite.Url);
			}
		}
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}
}
