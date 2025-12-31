using System.Reflection;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Navigation;

namespace Microsoft.Office.Server.Compliance;

internal class TimeBasedHoldFeatureReceiver : SPFeatureReceiver
{
	private const string AllowSubsOnTopNavigation = "AllowSubwebsOnTopNavigation";

	private const string CaseDeleteEventReceiverName = "CaseDeleteEventReceiver";

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		if (properties == null || properties.Feature == null || !(properties.Feature.Parent is SPSite sPSite))
		{
			return;
		}
		Assembly executingAssembly = Assembly.GetExecutingAssembly();
		string fullName = executingAssembly.FullName;
		SPEventReceiverDefinition sPEventReceiverDefinition = sPSite.RootWeb.EventReceivers.Add();
		sPEventReceiverDefinition.Name = "CaseDeleteEventReceiver";
		sPEventReceiverDefinition.Type = SPEventReceiverType.WebDeleting;
		sPEventReceiverDefinition.Type = SPEventReceiverType.SiteDeleting;
		sPEventReceiverDefinition.Assembly = fullName;
		sPEventReceiverDefinition.Class = "Microsoft.Office.Server.Discovery.CaseDeleteEventReceiver";
		sPEventReceiverDefinition.Synchronization = SPEventReceiverSynchronization.Synchronous;
		sPEventReceiverDefinition.Update();
		if (!sPSite.RootWeb.AllProperties.ContainsKey("AllowSubwebsOnTopNavigation"))
		{
			sPSite.RootWeb.AllProperties.Add("AllowSubwebsOnTopNavigation", false.ToString());
		}
		else
		{
			sPSite.RootWeb.AllProperties["AllowSubwebsOnTopNavigation"] = false.ToString();
		}
		SPNavigationNodeCollection quickLaunch = sPSite.RootWeb.Navigation.QuickLaunch;
		if (quickLaunch != null)
		{
			for (int num = quickLaunch.Count - 1; num >= 0; num--)
			{
				quickLaunch[num].Delete();
			}
			quickLaunch.AddAsLast(new SPNavigationNode("$Resources:dlccore,ComplianceSourceGroupsListTitle;", EcmCommonUrls.GetUrl(sPSite.RootWeb, EcmCommonUrls.Id.EDiscoverySourceGroupsList)));
			quickLaunch.AddAsLast(new SPNavigationNode("$Resources:dlccore,EDiscoverySourcesListTitle;", EcmCommonUrls.GetUrl(sPSite.RootWeb, EcmCommonUrls.Id.EDiscoverySourcesList)));
		}
		sPSite.RootWeb.Update();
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
