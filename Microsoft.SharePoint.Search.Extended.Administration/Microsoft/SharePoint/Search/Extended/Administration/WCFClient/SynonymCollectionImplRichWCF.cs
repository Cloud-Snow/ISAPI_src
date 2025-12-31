using System;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

internal class SynonymCollectionImplRichWCF : SynonymCollectionImplWCF
{
	private readonly List<Synonym> synonyms;

	public override Synonym this[string name] => GetSynonym(name);

	public override int Count
	{
		get
		{
			if (filter != null)
			{
				int num = 0;
				List<Synonym>.Enumerator enumerator = synonyms.GetEnumerator();
				while (enumerator.MoveNext())
				{
					if (enumerator.Current.Name.Contains(filter))
					{
						num++;
					}
				}
				return num;
			}
			return synonyms.Count;
		}
	}

	public SynonymCollectionImplRichWCF(Keyword keyword, IEnumerable<SearchSettingDTO> settings, ServiceLocator<KeywordService> serviceLocator)
		: base(keyword, serviceLocator)
	{
		synonyms = new List<Synonym>();
		foreach (SearchSettingDTO setting in settings)
		{
			if (setting is SynonymDTO)
			{
				synonyms.Add((Synonym)domainObjectFactory.CreateSearchSetting(setting, serviceLocator, keyword));
			}
		}
	}

	public override DateTime? RemoveSearchSetting(string name)
	{
		DateTime? result = base.RemoveSearchSetting(name);
		foreach (Synonym synonym in synonyms)
		{
			if (synonym.Name.Equals(name))
			{
				synonyms.Remove(synonym);
				break;
			}
		}
		return result;
	}

	public override void Clear()
	{
		base.Clear();
		if (filter != null)
		{
			foreach (Synonym synonym in synonyms)
			{
				if (synonym.Name.Contains(filter))
				{
					synonyms.Remove(synonym);
				}
			}
			return;
		}
		synonyms.Clear();
	}

	public override bool Remove(Synonym s)
	{
		bool result = base.Remove(s);
		synonyms.Remove(s);
		return result;
	}

	public override void Add(Synonym ss)
	{
		synonyms.Add(ss);
	}

	public override Synonym AddSynonym(string synonym, string term, string desc, DateTime? start, DateTime? end, Context cx, SynonymExpansionType type)
	{
		Synonym synonym2 = base.AddSynonym(synonym, term, desc, start, end, cx, type);
		Add(synonym2);
		return synonym2;
	}

	public override Synonym GetSynonym(string synonym)
	{
		if (filter != null && !synonym.Contains(filter))
		{
			return null;
		}
		foreach (Synonym synonym2 in synonyms)
		{
			if (synonym2.Term.Equals(synonym))
			{
				return synonym2;
			}
		}
		return null;
	}

	public override bool Contains(Synonym s)
	{
		return synonyms.Contains(s);
	}

	public override bool ContainsSynonym(string synonym)
	{
		if (filter != null && !synonym.Contains(filter))
		{
			return false;
		}
		foreach (Synonym synonym2 in synonyms)
		{
			if (synonym2.Name.Equals(synonym))
			{
				return true;
			}
		}
		return false;
	}

	public override IEnumerator<Synonym> GetEnumerator()
	{
		return GetEnumerator(SynonymSortField.Term);
	}

	public override IEnumerator<Synonym> GetEnumerator(SynonymSortField field)
	{
		return GetEnumerator(field, SortDirection.Ascending, 0, Count);
	}

	public override IEnumerator<Synonym> GetEnumerator(int offset, int count)
	{
		return GetEnumerator(SynonymSortField.Term, SortDirection.Ascending, offset, count);
	}

	public override IEnumerator<Synonym> GetEnumerator(SynonymSortField sortField, SortDirection sortDirection)
	{
		return GetEnumerator(sortField, sortDirection, 0, Count);
	}

	public override IEnumerator<Synonym> GetEnumerator(SynonymSortField sortField, SortDirection sortDirection, int offset, int count)
	{
		switch (sortField)
		{
		case SynonymSortField.Name:
			if (sortDirection == SortDirection.Ascending)
			{
				synonyms.Sort((Synonym s1, Synonym s2) => s1.Name.CompareTo(s2.Name));
			}
			else
			{
				synonyms.Sort((Synonym s1, Synonym s2) => s2.Name.CompareTo(s1.Name));
			}
			break;
		case SynonymSortField.EndDate:
			synonyms.Sort(delegate(Synonym s1, Synonym s2)
			{
				if (!s1.EndDate.HasValue && !s2.EndDate.HasValue)
				{
					return 0;
				}
				if (!s1.EndDate.HasValue)
				{
					return 1;
				}
				if (!s2.EndDate.HasValue)
				{
					return -1;
				}
				DateTime value = s1.EndDate.Value;
				DateTime value2 = s2.EndDate.Value;
				return (sortDirection != SortDirection.Ascending) ? value2.CompareTo(value) : value.CompareTo(value2);
			});
			break;
		case SynonymSortField.StartDate:
			synonyms.Sort(delegate(Synonym s1, Synonym s2)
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
		case SynonymSortField.Term:
			if (sortDirection == SortDirection.Ascending)
			{
				synonyms.Sort((Synonym s1, Synonym s2) => s1.Term.CompareTo(s2.Term));
			}
			else
			{
				synonyms.Sort((Synonym s1, Synonym s2) => s2.Term.CompareTo(s1.Term));
			}
			break;
		case SynonymSortField.LastChanged:
			if (sortDirection == SortDirection.Ascending)
			{
				synonyms.Sort((Synonym s1, Synonym s2) => s1.LastChanged.CompareTo(s2.LastChanged));
			}
			else
			{
				synonyms.Sort((Synonym s1, Synonym s2) => s2.LastChanged.CompareTo(s1.LastChanged));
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
		return synonyms.GetRange(offset, count).GetEnumerator();
	}
}
