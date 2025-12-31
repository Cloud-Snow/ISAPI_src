using System;
using System.Collections.Generic;
using Microsoft.SharePoint;

namespace Microsoft.Office.RecordsManagement.Preservation;

public class PreservationFeatureReceiver : SPFeatureReceiver
{
	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		base.FeatureUpgrading(properties, upgradeActionName, parameters);
		SPFeature feature = properties.Feature;
		if (!(feature.Parent is SPSite site))
		{
			throw new InvalidOperationException();
		}
		if (string.Equals(upgradeActionName, "EnsureEventReceivers", StringComparison.Ordinal))
		{
			EnsurePreservationEventReceivers(site);
		}
	}

	private static void EnsurePreservationEventReceivers(SPSite site)
	{
		HoldSettings holdSettings = new HoldSettings(site);
		if (holdSettings.GetAllHolds().Count > 0)
		{
			HoldSettings.EnsurePreservationEventReceivers(site, force: true);
		}
	}
}
