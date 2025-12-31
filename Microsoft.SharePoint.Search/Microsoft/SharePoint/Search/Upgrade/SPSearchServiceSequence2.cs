using System;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[ActionBaseType(typeof(SPSearchServiceAction))]
[Guid("3C35EB55-FF97-46d9-8D1D-F1669DE3D766")]
[TargetSchemaVersion("4.0.2.0")]
[TargetUpgradableObject(typeof(SPPrejoinedFarm))]
internal sealed class SPSearchServiceSequence2 : SPPrejoinedFarmSequence
{
	private SPSearchService m_service;

	internal SPSearchService SearchService
	{
		get
		{
			if (m_service == null)
			{
				SPFarm farm = base.Farm;
				m_service = farm.Services.GetValue<SPSearchService>("SPSearch");
				if (m_service == null)
				{
					m_service = farm.Services.GetValue<SPSearchService>("SPSearch4");
				}
			}
			return m_service;
		}
	}

	public override bool IsApplicable
	{
		get
		{
			if (SearchService == null)
			{
				return false;
			}
			return 0 != string.Compare(SearchService.Name, "SPSearch4", StringComparison.OrdinalIgnoreCase);
		}
	}

	public override void PostUpgrade()
	{
		if (base.Session.MajorVersionUpgrade)
		{
			base.Log.DebugTag(2474582u, "Updating existing WSS Search service instance objects in the PostUpgrade method of a V2V upgrade scenario.");
			foreach (SPServiceInstance instance in SearchService.Instances)
			{
				SPSearchServiceInstance sPSearchServiceInstance = instance as SPSearchServiceInstance;
				if (!(sPSearchServiceInstance == null))
				{
					base.Log.DebugTag(2474583u, string.Format(CultureInfo.InvariantCulture, "Found wss search service instance, status {0}", new object[1] { instance.Status.ToString() }));
					if (sPSearchServiceInstance.Status == SPObjectStatus.Online)
					{
						base.Log.DebugTag(2474584u, string.Format(CultureInfo.InvariantCulture, "Updating specific objects associated with existing SPSearchServiceInstance {0}", new object[1] { instance.Name }));
						sPSearchServiceInstance.UpdateExistingSearchServiceInstanceObjects();
					}
				}
			}
		}
		base.PostUpgrade();
	}
}
