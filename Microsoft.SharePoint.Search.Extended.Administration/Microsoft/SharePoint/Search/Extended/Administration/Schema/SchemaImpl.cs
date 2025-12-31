using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

internal class SchemaImpl : ServiceClient<ServiceLocator<SchemaService>, SchemaService>, Schema
{
	private ManagedPropertyCollection allManagedProperties;

	private CategoryCollection allCategories;

	private FullTextIndexCollection allFullTextIndecies;

	private RankProfileCollection allRankProfiles;

	public ManagedPropertyCollection AllManagedProperties
	{
		get
		{
			if (allManagedProperties == null)
			{
				allManagedProperties = new ManagedPropertyCollectionImpl(serviceLocator);
			}
			return allManagedProperties;
		}
	}

	public CategoryCollection AllCategories
	{
		get
		{
			if (allCategories == null)
			{
				allCategories = new CategoryCollectionImpl(serviceLocator);
			}
			return allCategories;
		}
	}

	public FullTextIndexCollection AllFullTextIndecies
	{
		get
		{
			if (allFullTextIndecies == null)
			{
				allFullTextIndecies = new FullTextIndexCollectionImpl(serviceLocator);
			}
			return allFullTextIndecies;
		}
	}

	public RankProfileCollection AllRankProfiles
	{
		get
		{
			if (allRankProfiles == null)
			{
				allRankProfiles = new RankProfileCollectionImpl(serviceLocator);
			}
			return allRankProfiles;
		}
	}

	public SchemaImpl(ServiceLocator<SchemaService> serviceLocator)
		: base(serviceLocator)
	{
	}

	public IEnumerable<CrawledProperty> QueryCrawledProperties(string filter, int offset, int count)
	{
		IList<CrawledProperty> list = new List<CrawledProperty>();
		IList<CrawledPropertyDTO> list2 = interceptor.Execute(() => base.Service.GetQueryCrawledProperties(filter, offset, count));
		foreach (CrawledPropertyDTO item in list2)
		{
			list.Add(new CrawledPropertyImpl(item, serviceLocator));
		}
		return list;
	}
}
