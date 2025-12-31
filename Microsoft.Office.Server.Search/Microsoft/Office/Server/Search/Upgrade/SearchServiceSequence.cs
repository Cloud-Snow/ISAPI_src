using System.Runtime.InteropServices;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[ActionBaseType(typeof(Microsoft.Office.Server.Search.Upgrade.SearchServiceAction))]
[Guid("C8A0B463-1852-4F3B-8FD3-216C4D19585A")]
[TargetSchemaVersion("15.0.1.0")]
[TargetUpgradableObject(typeof(SPFarm))]
internal sealed class SearchServiceSequence : SPPersistedObjectSequence
{
	private SearchService m_service;

	internal SearchService SearchService
	{
		get
		{
			if (m_service == null)
			{
				SPFarm sPFarm = base.UpgradableObject as SPFarm;
				m_service = sPFarm.Services.GetValue<SearchService>("OSearch");
				if (m_service == null)
				{
					m_service = sPFarm.Services.GetValue<SearchService>("OSearch16");
				}
			}
			return m_service;
		}
	}

	public override void AddNextLevelObjects()
	{
		base.AddNextLevelObjects();
		SPFarm sPFarm = base.UpgradableObject as SPFarm;
		SearchQueryAndSiteSettingsService searchQueryAndSiteSettingsService = (SearchQueryAndSiteSettingsService)sPFarm.GetObject(string.Empty, sPFarm.Id, typeof(SearchQueryAndSiteSettingsService));
		if (!(searchQueryAndSiteSettingsService != null))
		{
			return;
		}
		foreach (SearchServiceApplication application in searchQueryAndSiteSettingsService.Applications)
		{
			base.HierarchyManager.AddNextLevelObject(SearchService, application);
		}
	}

	public override void PostUpgrade()
	{
		if (SearchService != null)
		{
			SearchService.ResetHealthRulesRegistration();
		}
		base.PostUpgrade();
	}
}
