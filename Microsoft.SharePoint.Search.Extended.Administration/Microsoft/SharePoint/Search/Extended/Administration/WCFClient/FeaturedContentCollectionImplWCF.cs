using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

internal class FeaturedContentCollectionImplWCF : SearchSettingImplCollectionWCF<FeaturedContent>, FeaturedContentCollection, ICollection<FeaturedContent>, IEnumerable<FeaturedContent>, IEnumerable
{
	public override FeaturedContent this[string name] => GetFeaturedContent(name);

	public FeaturedContentCollectionImplWCF(Keyword keyword, ServiceLocator<KeywordService> serviceLocator, string filter)
		: base(keyword, serviceLocator, filter)
	{
	}

	public virtual FeaturedContent GetFeaturedContent(string name)
	{
		if (name == null)
		{
			throw new ArgumentNullException("The name of the Featured Content cannot be null");
		}
		return GetSearchSetting(name);
	}

	public FeaturedContent AddFeaturedContent(string name)
	{
		return AddFeaturedContent(name, (Context)null);
	}

	public FeaturedContent AddFeaturedContent(string name, Context cx)
	{
		return AddFeaturedContent(name, null, cx);
	}

	public FeaturedContent AddFeaturedContent(string name, Uri uri)
	{
		return AddFeaturedContent(name, uri, null);
	}

	public FeaturedContent AddFeaturedContent(string name, Uri uri, Context cx)
	{
		return AddFeaturedContent(name, null, null, null, uri, null, null, null, cx);
	}

	public FeaturedContent AddFeaturedContent(string name, string teaser, string teaserContentType, Uri uri)
	{
		return AddFeaturedContent(name, null, teaser, teaserContentType, uri, null, null, null, null);
	}

	public virtual FeaturedContent AddFeaturedContent(string name, string description, string teaser, string teaserContentType, Uri uri, short? position, DateTime? start, DateTime? end, Context cx)
	{
		if (name == null)
		{
			throw new ArgumentNullException("The name of the Featured Content cannot be null");
		}
		FeaturedContentDTO searchSetting = dtoFactory.CreateFeaturedContentDTO(keyword.Id, name, description, teaser, teaserContentType, uri, position, dtoFactory.CreateSearchSettingGroupDTO(keyword.Group.Id), start, end);
		long? contextid = cx?.Id;
		SearchSettingDTO searchSettingDTO = AddSearchSetting(searchSetting, contextid);
		((KeywordImplWCF)keyword).LastChanged = searchSettingDTO.LastChanged.ToLocalTime();
		return (FeaturedContent)domainObjectFactory.CreateSearchSetting(searchSettingDTO, serviceLocator, keyword);
	}

	public virtual bool RemoveFeaturedContent(string name)
	{
		if (name == null)
		{
			throw new ArgumentNullException("The name of the Featured Content cannot be null");
		}
		return RemoveSearchSetting(name).HasValue;
	}

	public virtual bool ContainsFeaturedContent(string name)
	{
		if (name == null)
		{
			throw new ArgumentNullException("The name of the Featured Content cannot be null");
		}
		return ContainsSearchSetting(name);
	}

	public virtual IEnumerator<FeaturedContent> GetEnumerator(FeaturedContentSortField sortField, SortDirection sortDirection, int offset, int count)
	{
		if (offset < 0)
		{
			throw new ArgumentOutOfRangeException("The requested offset is " + offset + ", but cannot be negative");
		}
		if (count < 0)
		{
			throw new ArgumentOutOfRangeException("The requested count is " + count + ", but cannot be negative");
		}
		List<FeaturedContent> list = new List<FeaturedContent>();
		int num = count / 100;
		int remaining = count % 100;
		int actualIterations = 0;
		bool flag = false;
		int i;
		for (i = 0; i < num; i++)
		{
			IList<FeaturedContentDTO> list2 = interceptor.Execute(() => base.Service.GetFeaturedContentPagedResult(keyword.Id, sortField, sortDirection, offset + i * 100, 100, filter));
			foreach (FeaturedContentDTO item in list2)
			{
				list.Add((FeaturedContent)domainObjectFactory.CreateSearchSetting(item, serviceLocator, keyword));
			}
			if (list2.Count < 100)
			{
				flag = true;
				break;
			}
			actualIterations++;
		}
		if (remaining > 0 && !flag)
		{
			IList<FeaturedContentDTO> list3 = interceptor.Execute(() => base.Service.GetFeaturedContentPagedResult(keyword.Id, sortField, sortDirection, offset + actualIterations * 100, remaining, filter));
			foreach (FeaturedContentDTO item2 in list3)
			{
				list.Add((FeaturedContent)domainObjectFactory.CreateSearchSetting(item2, serviceLocator, keyword));
			}
		}
		return list.GetEnumerator();
	}

	public virtual IEnumerator<FeaturedContent> GetEnumerator(FeaturedContentSortField sortField, SortDirection sortDirection)
	{
		return GetEnumerator(sortField, sortDirection, 0, int.MaxValue);
	}

	public override IEnumerator<FeaturedContent> GetEnumerator()
	{
		return GetEnumerator(FeaturedContentSortField.Name, SortDirection.Ascending);
	}
}
