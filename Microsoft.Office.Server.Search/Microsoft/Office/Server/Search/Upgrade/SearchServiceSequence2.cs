using System;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[ActionBaseType(typeof(Microsoft.Office.Server.Search.Upgrade.SearchService2Action))]
[Guid("8933831E-FEAA-49c3-937B-1046FF5F108E")]
[TargetSchemaVersion("15.0.1.0")]
[TargetUpgradableObject(typeof(SPPrejoinedFarm))]
internal sealed class SearchServiceSequence2 : SPPrejoinedFarmSequence
{
	private SearchService m_service;

	internal SearchService SearchService
	{
		get
		{
			if (m_service == null)
			{
				SPFarm farm = base.Farm;
				m_service = farm.Services.GetValue<SearchService>("OSearch");
				if (m_service == null)
				{
					m_service = farm.Services.GetValue<SearchService>("OSearch16");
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
			return 0 != string.Compare(SearchService.Name, "OSearch16", StringComparison.OrdinalIgnoreCase);
		}
	}

	public override void AddNextLevelObjects()
	{
		base.AddNextLevelObjects();
		foreach (SearchServiceApplication searchApplication in SearchService.SearchApplications)
		{
			base.HierarchyManager.AddNextLevelObject(SearchService, searchApplication);
		}
	}
}
