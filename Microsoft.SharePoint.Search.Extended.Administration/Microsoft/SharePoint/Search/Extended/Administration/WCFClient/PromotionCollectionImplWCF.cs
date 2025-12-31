using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

internal class PromotionCollectionImplWCF : SearchSettingImplCollectionWCF<Promotion>, PromotionCollection, ICollection<Promotion>, IEnumerable<Promotion>, IEnumerable
{
	public override Promotion this[string name] => GetSearchSetting(name);

	public virtual int PromotionCount
	{
		get
		{
			int num = 0;
			using IEnumerator<Promotion> enumerator = GetEnumerator();
			while (enumerator.MoveNext())
			{
				Promotion current = enumerator.Current;
				if (current.BoostValue >= 0)
				{
					num++;
				}
			}
			return num;
		}
	}

	public virtual int DemotionCount
	{
		get
		{
			int num = 0;
			using IEnumerator<Promotion> enumerator = GetEnumerator();
			while (enumerator.MoveNext())
			{
				Promotion current = enumerator.Current;
				if (current.BoostValue < 0)
				{
					num++;
				}
			}
			return num;
		}
	}

	public PromotionCollectionImplWCF(Keyword keyword, ServiceLocator<KeywordService> serviceLocator, string filter)
		: base(keyword, serviceLocator, filter)
	{
	}

	public PromotionCollectionImplWCF(Keyword keyword, ServiceLocator<KeywordService> serviceLocator, DateTime? since)
		: base(keyword, serviceLocator)
	{
	}

	public virtual Promotion GetPromotion(string name)
	{
		if (name == null)
		{
			throw new ArgumentNullException("The promotion name cannot be null");
		}
		return GetSearchSetting(name);
	}

	public virtual Promotion AddPromotion(string name)
	{
		return AddPromotion(name, null);
	}

	public virtual Promotion AddPromotion(string name, Context cx)
	{
		return AddPromotion(name, null, 0, null, null, cx);
	}

	public virtual Promotion AddPromotion(string name, string description, int boostValue, DateTime? start, DateTime? end, Context cx)
	{
		if (name == null)
		{
			throw new ArgumentNullException("The promotion name cannot be null");
		}
		PromotionDTO searchSetting = dtoFactory.CreatePromotionDTO(keyword.Id, name, description, boostValue, new SearchSettingGroupDTO(keyword.Group.Id), start, end);
		long? contextid = cx?.Id;
		SearchSettingDTO searchSettingDTO = AddSearchSetting(searchSetting, contextid);
		((KeywordImplWCF)keyword).LastChanged = searchSettingDTO.LastChanged.ToLocalTime();
		return (Promotion)domainObjectFactory.CreateSearchSetting(searchSettingDTO, serviceLocator, keyword);
	}

	public virtual bool RemovePromotion(string name)
	{
		if (name == null)
		{
			throw new ArgumentNullException("The promotion name cannot be null");
		}
		return RemoveSearchSetting(name).HasValue;
	}

	public virtual bool ContainsPromotion(string name)
	{
		if (name == null)
		{
			throw new ArgumentNullException("The promotion name cannot be null");
		}
		return ContainsSearchSetting(name);
	}

	public virtual IEnumerator<Promotion> GetEnumerator(PromotionSortField sortField, SortDirection sortDirection, int offset, int count)
	{
		if (offset < 0)
		{
			throw new ArgumentOutOfRangeException("The requested offset is " + offset + ", but cannot be negative");
		}
		if (count < 0)
		{
			throw new ArgumentOutOfRangeException("The requested count is " + count + ", but cannot be negative");
		}
		List<Promotion> list = new List<Promotion>();
		int num = count / 100;
		int remaining = count % 100;
		int actualIterations = 0;
		bool flag = false;
		int i;
		for (i = 0; i < num; i++)
		{
			IList<PromotionDTO> list2 = interceptor.Execute(() => base.Service.GetPromotionPagedResult(keyword.Id, sortField, sortDirection, offset + i * 100, 100, filter));
			foreach (PromotionDTO item in list2)
			{
				list.Add((Promotion)domainObjectFactory.CreateSearchSetting(item, serviceLocator, keyword));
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
			IList<PromotionDTO> list3 = interceptor.Execute(() => base.Service.GetPromotionPagedResult(keyword.Id, sortField, sortDirection, offset + actualIterations * 100, remaining, filter));
			foreach (PromotionDTO item2 in list3)
			{
				list.Add((Promotion)domainObjectFactory.CreateSearchSetting(item2, serviceLocator, keyword));
			}
		}
		return list.GetEnumerator();
	}

	public virtual IEnumerator<Promotion> GetEnumerator(PromotionSortField sortField, SortDirection sortDirection)
	{
		return GetEnumerator(sortField, sortDirection, 0, int.MaxValue);
	}

	public override IEnumerator<Promotion> GetEnumerator()
	{
		return GetEnumerator(PromotionSortField.Name, SortDirection.Ascending);
	}

	public virtual IEnumerator<Promotion> GetPromotionEnumerator(PromotionSortField sortField, SortDirection sortDirection, int offset, int count)
	{
		if (offset < 0)
		{
			throw new ArgumentOutOfRangeException("The requested offset is " + offset + ", but cannot be negative");
		}
		if (count < 0)
		{
			throw new ArgumentOutOfRangeException("The requested count is " + count + ", but cannot be negative");
		}
		ICollection<Promotion> collection = new List<Promotion>();
		int num = 0;
		IEnumerator<Promotion> enumerator = GetEnumerator(sortField, sortDirection);
		while (enumerator.MoveNext())
		{
			Promotion current = enumerator.Current;
			if (current.BoostValue >= 0)
			{
				if (num >= offset && num < offset + count)
				{
					collection.Add(current);
				}
				num++;
			}
		}
		return collection.GetEnumerator();
	}

	public virtual IEnumerator<Promotion> GetPromotionEnumerator(PromotionSortField sortField, SortDirection sortDirection)
	{
		return GetPromotionEnumerator(sortField, sortDirection, 0, int.MaxValue);
	}

	public virtual IEnumerator<Promotion> GetPromotionEnumerator()
	{
		return GetPromotionEnumerator(PromotionSortField.Name, SortDirection.Ascending);
	}

	public virtual IEnumerator<Promotion> GetDemotionEnumerator(PromotionSortField sortField, SortDirection sortDirection, int offset, int count)
	{
		if (offset < 0)
		{
			throw new ArgumentOutOfRangeException("The requested offset is " + offset + ", but cannot be negative");
		}
		if (count < 0)
		{
			throw new ArgumentOutOfRangeException("The requested count is " + count + ", but cannot be negative");
		}
		ICollection<Promotion> collection = new List<Promotion>();
		int num = 0;
		IEnumerator<Promotion> enumerator = GetEnumerator(sortField, sortDirection);
		while (enumerator.MoveNext())
		{
			Promotion current = enumerator.Current;
			if (current.BoostValue < 0)
			{
				if (num >= offset && num < offset + count)
				{
					collection.Add(current);
				}
				num++;
			}
		}
		return collection.GetEnumerator();
	}

	public virtual IEnumerator<Promotion> GetDemotionEnumerator(PromotionSortField sortField, SortDirection sortDirection)
	{
		return GetDemotionEnumerator(sortField, sortDirection, 0, int.MaxValue);
	}

	public virtual IEnumerator<Promotion> GetDemotionEnumerator()
	{
		return GetDemotionEnumerator(PromotionSortField.Name, SortDirection.Ascending);
	}
}
