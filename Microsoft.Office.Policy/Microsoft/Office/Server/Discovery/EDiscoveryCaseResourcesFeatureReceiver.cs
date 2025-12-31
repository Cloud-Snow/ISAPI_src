using System;
using System.Collections.Generic;
using System.Reflection;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.RecordsManagement.InformationPolicy;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Navigation;

namespace Microsoft.Office.Server.Discovery;

internal class EDiscoveryCaseResourcesFeatureReceiver : SPFeatureReceiver
{
	private const string CaseDeleteEventReceiverName = "CaseDeleteEventReceiver";

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		if (!((properties != null) & (properties.Feature != null)))
		{
			return;
		}
		using SPWeb sPWeb = properties.Feature.Parent as SPWeb;
		if (sPWeb == null)
		{
			return;
		}
		Assembly executingAssembly = Assembly.GetExecutingAssembly();
		string fullName = executingAssembly.FullName;
		SPEventReceiverDefinition sPEventReceiverDefinition = sPWeb.EventReceivers.Add();
		sPEventReceiverDefinition.Name = "CaseDeleteEventReceiver";
		sPEventReceiverDefinition.Type = SPEventReceiverType.WebDeleting;
		sPEventReceiverDefinition.Assembly = fullName;
		sPEventReceiverDefinition.Class = "Microsoft.Office.Server.Discovery.CaseDeleteEventReceiver";
		sPEventReceiverDefinition.Synchronization = SPEventReceiverSynchronization.Synchronous;
		sPEventReceiverDefinition.Update();
		SPContentTypeId id = new SPContentTypeId((string)sPWeb.Site.RootWeb.AllProperties["CaseCloseContentTypeId"]);
		SPContentType ct = sPWeb.AvailableContentTypes[id];
		ProjectPolicyItemListUtility.AddProjectPolicyItem(ProjectPolicyItemListUtility.GetProjectPolicyItemList(sPWeb.Site), sPWeb, ct);
		SPNavigationNodeCollection quickLaunch = sPWeb.Navigation.QuickLaunch;
		if (quickLaunch != null)
		{
			for (int num = quickLaunch.Count - 1; num >= 0; num--)
			{
				quickLaunch[num].Delete();
			}
			quickLaunch.AddAsLast(new SPNavigationNode("$Resources:dlccore,EDiscoverySourceGroupsListTitle;", EcmCommonUrls.GetUrl(sPWeb, EcmCommonUrls.Id.EDiscoverySourceGroupsList)));
			quickLaunch.AddAsLast(new SPNavigationNode("$Resources:dlccore,EDiscoverySavedSearchListTitle;", EcmCommonUrls.GetUrl(sPWeb, EcmCommonUrls.Id.EDiscoverySavedSearchesList)));
			quickLaunch.AddAsLast(new SPNavigationNode("$Resources:dlccore,EDiscoverySourcesListTitle;", EcmCommonUrls.GetUrl(sPWeb, EcmCommonUrls.Id.EDiscoverySourcesList)));
			quickLaunch.AddAsLast(new SPNavigationNode("$Resources:dlccore,EDiscoveryExportsListTitle;", EcmCommonUrls.GetUrl(sPWeb, EcmCommonUrls.Id.EDiscoveryExportsList)));
			quickLaunch.AddAsLast(new SPNavigationNode("$Resources:dlccore,DocumentsTitle;", EcmCommonUrls.GetUrl(sPWeb, EcmCommonUrls.Id.DocumentsLibQuickLaunch)));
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

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		base.FeatureUpgrading(properties, upgradeActionName, parameters);
		if (!(upgradeActionName == "AddActionType") || properties == null || properties.Feature == null || properties.Feature.Parent == null || !(properties.Feature.Parent is SPWeb { AllowUnsafeUpdates: var allowUnsafeUpdates } sPWeb))
		{
			return;
		}
		sPWeb.AllowUnsafeUpdates = true;
		try
		{
			SPField field = sPWeb.AvailableFields[DlcFieldIds.EDiscoveryActionType];
			Case obj = new Case(sPWeb);
			obj.SourceInstanceList.Fields.Add(field);
			obj.SourceInstanceList.Update();
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(1651102u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Error retrieving action type field", ex.ToString());
		}
		finally
		{
			sPWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
		}
	}
}
