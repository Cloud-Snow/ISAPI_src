using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

internal class SynonymCollectionImplWCF : SearchSettingImplCollectionWCF<Synonym>, SynonymCollection, ICollection<Synonym>, IEnumerable<Synonym>, IEnumerable
{
	public override Synonym this[string name] => base[name];

	public SynonymCollectionImplWCF(Keyword keyword, ServiceLocator<KeywordService> serviceLocator)
		: base(keyword, serviceLocator, (string)null)
	{
	}

	public override void Add(Synonym ss)
	{
		Synonym synonym = AddSynonym(ss.Name, ss.Term, ss.Description, ss.StartDate, ss.EndDate, null, ss.ExpansionType);
		ss = synonym;
	}

	public Synonym AddSynonym(string synonym)
	{
		return AddSynonym(synonym, SynonymExpansionType.TwoWay);
	}

	public Synonym AddSynonym(string synonym, SynonymExpansionType type)
	{
		return AddSynonym(synonym, synonym, type);
	}

	public Synonym AddSynonym(string synonym, string term)
	{
		return AddSynonym(synonym, term, SynonymExpansionType.TwoWay);
	}

	public Synonym AddSynonym(string synonym, string term, string description)
	{
		return AddSynonym(synonym, term, description, SynonymExpansionType.TwoWay);
	}

	public Synonym AddSynonym(string synonym, string term, string description, DateTime? start, DateTime? end)
	{
		return AddSynonym(synonym, term, description, start, end, SynonymExpansionType.TwoWay);
	}

	public Synonym AddSynonym(string synonym, string term, SynonymExpansionType type)
	{
		return AddSynonym(synonym, term, null, type);
	}

	public Synonym AddSynonym(string synonym, DateTime? start, DateTime? end)
	{
		return AddSynonym(synonym, synonym, null, start, end, SynonymExpansionType.TwoWay);
	}

	public Synonym AddSynonym(string synonym, DateTime? start, DateTime? end, SynonymExpansionType type)
	{
		return AddSynonym(synonym, synonym, null, start, end, null, type);
	}

	public Synonym AddSynonym(string synonym, Context c, SynonymExpansionType type)
	{
		return AddSynonym(synonym, synonym, null, null, null, c, type);
	}

	public Synonym AddSynonym(string synonym, Context c)
	{
		return AddSynonym(synonym, c, SynonymExpansionType.TwoWay);
	}

	public Synonym AddSynonym(string synonym, string term, string description, SynonymExpansionType type)
	{
		return AddSynonym(synonym, term, description, null, null, type);
	}

	public Synonym AddSynonym(string synonym, string term, string description, DateTime? start, DateTime? end, SynonymExpansionType type)
	{
		return AddSynonym(synonym, term, description, start, end, null, type);
	}

	public Synonym AddSynonym(string synonym, string term, string desc, DateTime? start, DateTime? end, Context cx)
	{
		return AddSynonym(synonym, term, desc, start, end, cx, SynonymExpansionType.TwoWay);
	}

	public virtual Synonym AddSynonym(string synonym, string term, string desc, DateTime? start, DateTime? end, Context cx, SynonymExpansionType type)
	{
		if (synonym == null)
		{
			throw new ArgumentNullException("The synonym cannot be null");
		}
		if (this[synonym] != null)
		{
			throw new AdminException(ErrorCodeRes.SynonymAlreadyExistsError, synonym);
		}
		long? contextId = cx?.Id;
		SynonymDTO dto = dtoFactory.CreateSynonymDTO(keyword.Id, synonym, term, desc, dtoFactory.CreateSearchSettingGroupDTO(keyword.Group.Id), contextId, start, end, type);
		SynonymDTO synonymDTO = interceptor.Execute(() => base.Service.AddSynonym(dto));
		keyword.LastChanged = synonymDTO.LastChanged.ToLocalTime();
		return (Synonym)domainObjectFactory.CreateSearchSetting(synonymDTO, serviceLocator, keyword);
	}

	public virtual Synonym GetSynonym(string synonym)
	{
		if (synonym == null)
		{
			throw new ArgumentNullException("The synonym cannot be null");
		}
		return GetSearchSetting(synonym);
	}

	public virtual bool ContainsSynonym(string synonym)
	{
		if (synonym == null)
		{
			throw new ArgumentNullException("The synonym cannot be null");
		}
		return ContainsSearchSetting(synonym);
	}

	public bool RemoveSynonym(string synonym)
	{
		if (synonym == null)
		{
			throw new ArgumentNullException("The synonym cannot be null");
		}
		return RemoveSearchSetting(synonym).HasValue;
	}

	public override IEnumerator<Synonym> GetEnumerator()
	{
		return GetEnumerator(SynonymSortField.Term);
	}

	public virtual IEnumerator<Synonym> GetEnumerator(SynonymSortField field)
	{
		return GetEnumerator(field, SortDirection.Ascending, 0, int.MaxValue);
	}

	public virtual IEnumerator<Synonym> GetEnumerator(int offset, int count)
	{
		return GetEnumerator(SynonymSortField.Term, SortDirection.Ascending, offset, count);
	}

	public virtual IEnumerator<Synonym> GetEnumerator(SynonymSortField sortField, SortDirection sortDirection)
	{
		return GetEnumerator(sortField, sortDirection, 0, int.MaxValue);
	}

	public virtual IEnumerator<Synonym> GetEnumerator(SynonymSortField sortField, SortDirection sortDirection, int offset, int count)
	{
		if (offset < 0)
		{
			throw new ArgumentOutOfRangeException("The requested offset is " + offset + ", but cannot be negative");
		}
		if (count < 0)
		{
			throw new ArgumentOutOfRangeException("The requested count is " + count + ", but cannot be negative");
		}
		List<Synonym> list = new List<Synonym>();
		int num = count / 100;
		int remaining = count % 100;
		int actualIterations = 0;
		bool flag = false;
		int i;
		for (i = 0; i < num; i++)
		{
			IList<SynonymDTO> list2 = interceptor.Execute(() => base.Service.GetSynonymPagedResult(keyword.Id, sortField, sortDirection, offset + i * 100, 100, filter));
			foreach (SynonymDTO item in list2)
			{
				list.Add((Synonym)domainObjectFactory.CreateSearchSetting(item, serviceLocator, keyword));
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
			IList<SynonymDTO> list3 = interceptor.Execute(() => base.Service.GetSynonymPagedResult(keyword.Id, sortField, sortDirection, offset + actualIterations * 100, remaining, filter));
			foreach (SynonymDTO item2 in list3)
			{
				list.Add((Synonym)domainObjectFactory.CreateSearchSetting(item2, serviceLocator, keyword));
			}
		}
		return list.GetEnumerator();
	}
}
