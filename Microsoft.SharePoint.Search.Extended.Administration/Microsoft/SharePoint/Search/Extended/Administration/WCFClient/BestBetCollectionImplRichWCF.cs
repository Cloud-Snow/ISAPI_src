using System;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

internal class BestBetCollectionImplRichWCF : BestBetCollectionImplWCF
{
	private readonly List<BestBet> bestBets;

	public override BestBet this[string name] => GetBestBet(name);

	public override int Count
	{
		get
		{
			int num = 0;
			if (filter != null)
			{
				List<BestBet>.Enumerator enumerator = bestBets.GetEnumerator();
				while (enumerator.MoveNext())
				{
					if (enumerator.Current.Name.Contains(filter))
					{
						num++;
					}
				}
				return num;
			}
			return bestBets.Count;
		}
	}

	public BestBetCollectionImplRichWCF(Keyword keyword, IEnumerable<SearchSettingDTO> settings, ServiceLocator<KeywordService> serviceLocator, string filter)
		: base(keyword, serviceLocator, filter)
	{
		bestBets = new List<BestBet>();
		foreach (SearchSettingDTO setting in settings)
		{
			if (setting is BestBetDTO)
			{
				bestBets.Add((BestBet)domainObjectFactory.CreateSearchSetting(setting, serviceLocator, keyword));
			}
		}
	}

	public override void Clear()
	{
		base.Clear();
		if (filter != null)
		{
			foreach (BestBet bestBet in bestBets)
			{
				if (bestBet.Name.Contains(filter))
				{
					bestBets.Remove(bestBet);
				}
			}
			return;
		}
		bestBets.Clear();
	}

	public override DateTime? RemoveSearchSetting(string name)
	{
		DateTime? result = base.RemoveSearchSetting(name);
		foreach (BestBet bestBet in bestBets)
		{
			if (bestBet.Name.Equals(name))
			{
				bestBets.Remove(bestBet);
				break;
			}
		}
		return result;
	}

	public override bool Remove(BestBet bb)
	{
		bool result = base.Remove(bb);
		bestBets.Remove(bb);
		return result;
	}

	public override bool Contains(BestBet bb)
	{
		return ContainsBestBet(bb.Name);
	}

	public override void Add(BestBet bb)
	{
		bestBets.Add(bb);
	}

	public override BestBet GetBestBet(string name)
	{
		if (filter != null && !name.Contains(filter))
		{
			return null;
		}
		foreach (BestBet bestBet in bestBets)
		{
			if (bestBet.Name.Equals(name))
			{
				return bestBet;
			}
		}
		return null;
	}

	public override BestBet AddBestBet(string name, string description, string teaser, string teaserContentType, Uri uri, short? position, DateTime? start, DateTime? end, Context cx)
	{
		BestBet bestBet = base.AddBestBet(name, description, teaser, teaserContentType, uri, position, start, end, cx);
		Add(bestBet);
		return bestBet;
	}

	public override bool ContainsBestBet(string name)
	{
		if (filter != null && !name.Contains(filter))
		{
			return false;
		}
		foreach (BestBet bestBet in bestBets)
		{
			if (bestBet.Name.Equals(name))
			{
				return true;
			}
		}
		return false;
	}

	public override IEnumerator<BestBet> GetEnumerator()
	{
		return GetEnumerator(BestBetSortField.Name, SortDirection.Ascending);
	}

	public override IEnumerator<BestBet> GetEnumerator(BestBetSortField sortField, SortDirection sortDirection)
	{
		return GetEnumerator(sortField, sortDirection, 0, int.MaxValue);
	}

	public override IEnumerator<BestBet> GetEnumerator(BestBetSortField sortField, SortDirection sortDirection, int offset, int count)
	{
		switch (sortField)
		{
		case BestBetSortField.Uri:
			if (sortDirection == SortDirection.Ascending)
			{
				bestBets.Sort((BestBet s1, BestBet s2) => (sortDirection != SortDirection.Ascending) ? s2.Uri.ToString().CompareTo(s1.Uri.ToString()) : s1.Uri.ToString().CompareTo(s2.Uri.ToString()));
			}
			break;
		case BestBetSortField.Position:
			bestBets.Sort((BestBet s1, BestBet s2) => (sortDirection != SortDirection.Ascending) ? s2.Position.CompareTo(s1.Position) : s1.Position.CompareTo(s2.Position));
			break;
		case BestBetSortField.Name:
			if (sortDirection == SortDirection.Ascending)
			{
				bestBets.Sort((BestBet s1, BestBet s2) => s1.Name.CompareTo(s2.Name));
			}
			else
			{
				bestBets.Sort((BestBet s1, BestBet s2) => s2.Name.CompareTo(s1.Name));
			}
			break;
		case BestBetSortField.EndDate:
			bestBets.Sort(delegate(BestBet s1, BestBet s2)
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
		case BestBetSortField.StartDate:
			bestBets.Sort(delegate(BestBet s1, BestBet s2)
			{
				if (!s1.StartDate.HasValue && !s2.StartDate.HasValue)
				{
					return 0;
				}
				if (!s1.StartDate.HasValue)
				{
					return 1;
				}
				if (!s2.StartDate.HasValue)
				{
					return -1;
				}
				DateTime value = s1.StartDate.Value;
				DateTime value2 = s2.StartDate.Value;
				return (sortDirection != SortDirection.Ascending) ? value2.CompareTo(value) : value.CompareTo(value2);
			});
			break;
		case BestBetSortField.LastChanged:
			if (sortDirection == SortDirection.Ascending)
			{
				bestBets.Sort((BestBet s1, BestBet s2) => s1.LastChanged.CompareTo(s2.LastChanged));
			}
			else
			{
				bestBets.Sort((BestBet s1, BestBet s2) => s2.LastChanged.CompareTo(s1.LastChanged));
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
		return bestBets.GetRange(offset, count).GetEnumerator();
	}
}
