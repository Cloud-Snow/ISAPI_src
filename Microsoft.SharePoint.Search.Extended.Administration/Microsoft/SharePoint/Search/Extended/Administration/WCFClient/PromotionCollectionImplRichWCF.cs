using System;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

internal class PromotionCollectionImplRichWCF : PromotionCollectionImplWCF
{
	private readonly List<Promotion> promotions;

	public override Promotion this[string name] => GetPromotion(name);

	public override int Count
	{
		get
		{
			if (filter != null)
			{
				int num = 0;
				List<Promotion>.Enumerator enumerator = promotions.GetEnumerator();
				while (enumerator.MoveNext())
				{
					if (enumerator.Current.Name.Contains(filter))
					{
						num++;
					}
				}
				return num;
			}
			return promotions.Count;
		}
	}

	public override int PromotionCount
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

	public override int DemotionCount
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

	public PromotionCollectionImplRichWCF(Keyword keyword, IEnumerable<SearchSettingDTO> settings, ServiceLocator<KeywordService> serviceLocator, string filter)
		: base(keyword, serviceLocator, filter)
	{
		promotions = new List<Promotion>();
		foreach (SearchSettingDTO setting in settings)
		{
			if (setting is PromotionDTO)
			{
				promotions.Add((Promotion)domainObjectFactory.CreateSearchSetting(setting, serviceLocator, keyword));
			}
		}
	}

	public override DateTime? RemoveSearchSetting(string name)
	{
		DateTime? result = base.RemoveSearchSetting(name);
		foreach (Promotion promotion in promotions)
		{
			if (promotion.Name.Equals(name))
			{
				promotions.Remove(promotion);
				break;
			}
		}
		return result;
	}

	public override bool Remove(Promotion bb)
	{
		bool result = base.Remove(bb);
		promotions.Remove(bb);
		return result;
	}

	public override void Clear()
	{
		base.Clear();
		if (filter != null)
		{
			foreach (Promotion promotion in promotions)
			{
				if (promotion.Name.Contains(filter))
				{
					promotions.Remove(promotion);
				}
			}
			return;
		}
		promotions.Clear();
	}

	public override bool Contains(Promotion p)
	{
		return ContainsPromotion(p.Name);
	}

	public override void Add(Promotion p)
	{
		promotions.Add(p);
	}

	public override Promotion GetPromotion(string name)
	{
		if (filter != null && !name.Contains(filter))
		{
			return null;
		}
		foreach (Promotion promotion in promotions)
		{
			if (promotion.Name.Equals(name))
			{
				return promotion;
			}
		}
		return null;
	}

	public override Promotion AddPromotion(string name, string description, int boostValue, DateTime? start, DateTime? end, Context cx)
	{
		Promotion promotion = base.AddPromotion(name, description, boostValue, start, end, cx);
		Add(promotion);
		return promotion;
	}

	public override bool RemovePromotion(string name)
	{
		return RemoveSearchSetting(name).HasValue;
	}

	public override bool ContainsPromotion(string name)
	{
		if (filter != null && !name.Contains(filter))
		{
			return false;
		}
		foreach (Promotion promotion in promotions)
		{
			if (promotion.Name.Equals(name))
			{
				return true;
			}
		}
		return false;
	}

	public override IEnumerator<Promotion> GetEnumerator(PromotionSortField sortField, SortDirection sortDirection, int offset, int count)
	{
		switch (sortField)
		{
		case PromotionSortField.Name:
			if (sortDirection == SortDirection.Ascending)
			{
				promotions.Sort((Promotion s1, Promotion s2) => s1.Name.CompareTo(s2.Name));
			}
			else
			{
				promotions.Sort((Promotion s1, Promotion s2) => s2.Name.CompareTo(s1.Name));
			}
			break;
		case PromotionSortField.EndDdate:
			promotions.Sort(delegate(Promotion s1, Promotion s2)
			{
				if (!s1.EndDate.HasValue && !s2.EndDate.HasValue)
				{
					return 0;
				}
				if (!s1.EndDate.HasValue)
				{
					return -1;
				}
				if (!s2.EndDate.HasValue)
				{
					return 1;
				}
				DateTime value = s1.EndDate.Value;
				DateTime value2 = s2.EndDate.Value;
				return (sortDirection != SortDirection.Ascending) ? value2.CompareTo(value) : value.CompareTo(value2);
			});
			break;
		case PromotionSortField.StartDate:
			promotions.Sort(delegate(Promotion s1, Promotion s2)
			{
				if (!s1.StartDate.HasValue && !s2.StartDate.HasValue)
				{
					return 0;
				}
				if (!s1.StartDate.HasValue)
				{
					return -1;
				}
				if (!s2.StartDate.HasValue)
				{
					return 1;
				}
				DateTime value = s1.StartDate.Value;
				DateTime value2 = s2.StartDate.Value;
				return (sortDirection != SortDirection.Ascending) ? value2.CompareTo(value) : value.CompareTo(value2);
			});
			break;
		case PromotionSortField.LastChanged:
			if (sortDirection == SortDirection.Ascending)
			{
				promotions.Sort((Promotion s1, Promotion s2) => s1.LastChanged.CompareTo(s2.LastChanged));
			}
			else
			{
				promotions.Sort((Promotion s1, Promotion s2) => s2.LastChanged.CompareTo(s1.LastChanged));
			}
			break;
		}
		if (offset > Count)
		{
			offset = Count;
		}
		if (count > Count)
		{
			count = Count;
		}
		if (offset + count > Count)
		{
			count -= offset;
		}
		return promotions.GetRange(offset, count).GetEnumerator();
	}

	public override IEnumerator<Promotion> GetEnumerator(PromotionSortField sortField, SortDirection sortDirection)
	{
		return GetEnumerator(sortField, sortDirection, 0, promotions.Count);
	}

	public override IEnumerator<Promotion> GetEnumerator()
	{
		return GetEnumerator(PromotionSortField.Name, SortDirection.Ascending);
	}

	public override IEnumerator<Promotion> GetPromotionEnumerator(PromotionSortField sortField, SortDirection sortDirection, int offset, int count)
	{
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

	public override IEnumerator<Promotion> GetPromotionEnumerator(PromotionSortField sortField, SortDirection sortDirection)
	{
		return GetPromotionEnumerator(sortField, sortDirection, 0, promotions.Count);
	}

	public override IEnumerator<Promotion> GetPromotionEnumerator()
	{
		return GetPromotionEnumerator(PromotionSortField.Name, SortDirection.Ascending);
	}

	public override IEnumerator<Promotion> GetDemotionEnumerator(PromotionSortField sortField, SortDirection sortDirection, int offset, int count)
	{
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

	public override IEnumerator<Promotion> GetDemotionEnumerator(PromotionSortField sortField, SortDirection sortDirection)
	{
		return GetDemotionEnumerator(sortField, sortDirection, 0, promotions.Count);
	}

	public override IEnumerator<Promotion> GetDemotionEnumerator()
	{
		return GetDemotionEnumerator(PromotionSortField.Name, SortDirection.Ascending);
	}
}
