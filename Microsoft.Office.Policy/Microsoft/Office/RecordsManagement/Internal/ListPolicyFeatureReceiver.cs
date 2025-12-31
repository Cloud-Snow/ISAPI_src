using System;
using System.Security.Permissions;
using Microsoft.Office.RecordsManagement.InformationPolicy;
using Microsoft.SharePoint;

namespace Microsoft.Office.RecordsManagement.Internal;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ListPolicyFeatureReceiver : SPFeatureReceiver
{
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		base.FeatureActivated(properties);
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (properties.Feature == null)
		{
			throw new ArgumentNullException("properties.Feature");
		}
		if (!(properties.Feature.Parent is SPSite { RootWeb: not null } sPSite))
		{
			throw new ArgumentNullException("properties.Feature.Parent");
		}
		if (!sPSite.RootWeb.Properties.ContainsKey(ListPolicySettings.AllowsListPolicySiteKey))
		{
			sPSite.RootWeb.Properties.Add(ListPolicySettings.AllowsListPolicySiteKey, bool.TrueString);
			sPSite.RootWeb.Properties.Update();
		}
	}
}
