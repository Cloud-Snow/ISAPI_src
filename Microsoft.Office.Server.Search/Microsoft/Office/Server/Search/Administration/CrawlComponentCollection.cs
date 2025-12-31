using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CrawlComponentCollection : UpdatableCollection<Guid, CrawlComponent>
{
	private SearchServiceApplication application;

	internal CrawlComponentCollection(SearchServiceApplication application)
	{
		this.application = application;
	}

	public CrawlComponent Create(SearchServiceInstance serviceInstance, string indexLocation)
	{
		if (serviceInstance == null || serviceInstance.Server == null)
		{
			throw new ArgumentNullException("serviceInstance");
		}
		if (serviceInstance.Status != SPObjectStatus.Online)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchServiceInstanceNoOnline));
		}
		Microsoft.Office.Server.Search.Administration.SearchApi.CrawlComponentInfo crawlComponentInfo = application.SettingsSearchApi.CreateCrawlComponent(serviceInstance.Server.Name, serviceInstance.Server.Id, indexLocation);
		ForceRefresh();
		return base[crawlComponentInfo.id];
	}

	protected override void Refresh()
	{
		Dictionary<Guid, CrawlComponent> dictionary = new Dictionary<Guid, CrawlComponent>();
		foreach (Microsoft.Office.Server.Search.Administration.SearchApi.CrawlComponentInfo crawlComponent in application.SettingsSearchApi.GetCrawlComponents())
		{
			if (values != null && values.TryGetValue(crawlComponent.id, out var value))
			{
				value.Refresh(crawlComponent);
			}
			else
			{
				value = new CrawlComponent(application, crawlComponent);
			}
			dictionary.Add(crawlComponent.id, value);
		}
		values = dictionary;
	}
}
