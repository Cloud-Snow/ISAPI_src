using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Administration;

namespace Microsoft.SharePoint.Portal;

internal sealed class StorageDeploymentFeatureReceiver : SPFeatureReceiver
{
	private static readonly PersonalSiteCapabilities capability = PersonalSiteCapabilities.Storage;

	private static readonly string[] dependentSiteFeatureIDs = new string[4] { "F661430E-C155-438e-A7C6-C68648F1B119", "E9C0FF81-D821-4771-8B4C-246AA7E5E9EB", "915c240e-a6cc-49b8-8b2c-0bff8b553ed3", "6928B0E5-5707-46a1-AE16-D6E52522D52B" };

	private static readonly string[] dependentWebFeatureIDs = new string[1] { "41BAA678-AD62-41ef-87E6-62C8917FC0AD" };

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1418688u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "FeatureActivated: StorageDeploymentFeatureReceiver...");
		SPSite sPSite = properties.Feature.Parent as SPSite;
		SPFeatureActivationPhase effectiveFeatureActivationPhase = SPFeatureActivationContext.Current.GetEffectiveFeatureActivationPhase(properties.Feature.DefinitionId);
		if (effectiveFeatureActivationPhase != SPFeatureActivationPhase.CopyingSiteFromSiteMaster)
		{
			string[] array = dependentSiteFeatureIDs;
			foreach (string g in array)
			{
				Guid featureId = new Guid(g);
				if (sPSite.Features[featureId] == null)
				{
					sPSite.Features.Add(featureId, force: false);
				}
			}
			SPWeb rootWeb = sPSite.RootWeb;
			if (rootWeb != null)
			{
				string[] array2 = dependentWebFeatureIDs;
				foreach (string g2 in array2)
				{
					Guid featureId2 = new Guid(g2);
					if (rootWeb.Features[featureId2] == null)
					{
						rootWeb.Features.Add(featureId2, force: false);
					}
				}
			}
		}
		if (effectiveFeatureActivationPhase != SPFeatureActivationPhase.CreatingSiteMaster)
		{
			CapabilitiesUtility capabilitiesUtility = new CapabilitiesUtility(sPSite);
			capabilitiesUtility.Add(capability);
		}
		ULS.SendTraceTag(1418689u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "FeatureActivated: StorageDeploymentFeatureReceiver: My Site MicroBlog List FeatureActivated Site = [{0}]", sPSite.Url);
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1418690u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "FeatureDeactivating: StorageDeploymentFeatureReceiver DeActivating Feature");
		SPSite sPSite = properties.Feature.Parent as SPSite;
		CapabilitiesUtility capabilitiesUtility = new CapabilitiesUtility(sPSite);
		capabilitiesUtility.Remove(capability);
		string[] array = dependentSiteFeatureIDs;
		foreach (string g in array)
		{
			sPSite.Features.Remove(new Guid(g), force: true);
		}
		SPWeb rootWeb = sPSite.RootWeb;
		if (rootWeb != null)
		{
			string[] array2 = dependentWebFeatureIDs;
			foreach (string g2 in array2)
			{
				rootWeb.Features.Remove(new Guid(g2), force: true);
			}
		}
		ULS.SendTraceTag(1418691u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "FeatureDeactivating: StorageDeploymentFeatureReceiver Feature DeActivation on Site = [{0}]", sPSite.Url);
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		ULS.SendTraceTag(1716305u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "FeatureUpgrading: StorageDeploymentFeatureReceiver upgrade action '{0}' starting.", upgradeActionName);
		base.FeatureUpgrading(properties, upgradeActionName, parameters);
		SPSite sPSite = properties.Feature.Parent as SPSite;
		if (upgradeActionName.Equals("EnableMySiteLayoutsFeature", StringComparison.OrdinalIgnoreCase))
		{
			sPSite.Features.Add(new Guid("6928B0E5-5707-46a1-AE16-D6E52522D52B"), force: true);
		}
		if (upgradeActionName.Equals("AddToPersonalSiteCapabilities", StringComparison.OrdinalIgnoreCase))
		{
			CapabilitiesUtility capabilitiesUtility = new CapabilitiesUtility(sPSite);
			capabilitiesUtility.EnsureCapabilities(capability);
		}
		ULS.SendTraceTag(1716306u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "FeatureUpgrading: StorageDeploymentFeatureReceiver upgrade action '{0}' complete.", upgradeActionName);
	}
}
