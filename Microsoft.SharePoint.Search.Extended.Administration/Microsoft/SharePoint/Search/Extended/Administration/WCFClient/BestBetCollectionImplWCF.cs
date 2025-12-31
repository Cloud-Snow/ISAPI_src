using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

internal class BestBetCollectionImplWCF : SearchSettingImplCollectionWCF<BestBet>, BestBetCollection, ICollection<BestBet>, IEnumerable<BestBet>, IEnumerable
{
	public override BestBet this[string name] => GetBestBet(name);

	public BestBetCollectionImplWCF(Keyword keyword, ServiceLocator<KeywordService> serviceLocator, string filter)
		: base(keyword, serviceLocator, filter)
	{
	}

	public BestBetCollectionImplWCF(Keyword keyword, ServiceLocator<KeywordService> serviceLocator)
		: base(keyword, serviceLocator)
	{
	}

	public virtual BestBet GetBestBet(string name)
	{
		if (name == null)
		{
			throw new ArgumentNullException("The name of the Best Bet cannot be null");
		}
		return GetSearchSetting(name);
	}

	public BestBet AddBestBet(string name)
	{
		return AddBestBet(name, (Context)null);
	}

	public BestBet AddBestBet(string name, Context cx)
	{
		return AddBestBet(name, null, cx);
	}

	public BestBet AddBestBet(string name, Uri uri)
	{
		return AddBestBet(name, uri, null);
	}

	public BestBet AddBestBet(string name, Uri uri, Context cx)
	{
		return AddBestBet(name, null, null, null, uri, null, null, null, cx);
	}

	public BestBet AddBestBet(string name, string teaser, string teaserContentType, Uri uri)
	{
		return AddBestBet(name, null, teaser, teaserContentType, uri, null, null, null, null);
	}

	public virtual BestBet AddBestBet(string name, string description, string teaser, string teaserContentType, Uri uri, short? position, DateTime? start, DateTime? end, Context cx)
	{
		BestBetDTO searchSetting = dtoFactory.CreateBestBetDTO(keyword.Id, name, description, teaser, teaserContentType, uri, position, dtoFactory.CreateSearchSettingGroupDTO(keyword.Group.Id), start, end);
		long? contextid = cx?.Id;
		SearchSettingDTO searchSettingDTO = AddSearchSetting(searchSetting, contextid);
		keyword.LastChanged = searchSettingDTO.LastChanged.ToLocalTime();
		return (BestBet)domainObjectFactory.CreateSearchSetting(searchSettingDTO, serviceLocator, keyword);
	}

	public virtual bool RemoveBestBet(string name)
	{
		if (name == null)
		{
			throw new ArgumentNullException("The name of the Best Bet cannot be null");
		}
		return RemoveSearchSetting(name).HasValue;
	}

	public virtual bool ContainsBestBet(string name)
	{
		if (name == null)
		{
			throw new ArgumentNullException("The name of the Best Bet cannot be null");
		}
		return ContainsSearchSetting(name);
	}

	public override IEnumerator<BestBet> GetEnumerator()
	{
		return GetEnumerator(BestBetSortField.Name, SortDirection.Ascending);
	}

	public virtual IEnumerator<BestBet> GetEnumerator(BestBetSortField sortField, SortDirection sortDirection)
	{
		return GetEnumerator(sortField, sortDirection, 0, int.MaxValue);
	}

	public virtual IEnumerator<BestBet> GetEnumerator(BestBetSortField sortField, SortDirection sortDirection, int offset, int count)
	{
		if (offset < 0)
		{
			throw new ArgumentOutOfRangeException("The requested offset is " + offset + ", but cannot be negative");
		}
		if (count < 0)
		{
			throw new ArgumentOutOfRangeException("The requested count is " + count + ", but cannot be negative");
		}
		List<BestBet> list = new List<BestBet>();
		int num = count / 100;
		int remaining = count % 100;
		int actualIterations = 0;
		bool flag = false;
		int i;
		for (i = 0; i < num; i++)
		{
			IList<BestBetDTO> list2 = interceptor.Execute(() => base.Service.GetBestBetPagedResult(keyword.Id, sortField, sortDirection, offset + i * 100, 100, filter));
			foreach (BestBetDTO item in list2)
			{
				list.Add((BestBet)domainObjectFactory.CreateSearchSetting(item, serviceLocator, keyword));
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
			IList<BestBetDTO> list3 = interceptor.Execute(() => base.Service.GetBestBetPagedResult(keyword.Id, sortField, sortDirection, offset + actualIterations * 100, remaining, filter));
			foreach (BestBetDTO item2 in list3)
			{
				list.Add((BestBet)domainObjectFactory.CreateSearchSetting(item2, serviceLocator, keyword));
			}
		}
		return list.GetEnumerator();
	}
}
