using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

internal class KeywordCollectionImplWCF : ServiceClient<ServiceLocator<KeywordService>, KeywordService>, KeywordCollection, ICollection<Keyword>, IEnumerable<Keyword>, IEnumerable
{
	protected readonly string nameFilter;

	protected readonly SearchSettingGroup group;

	public int Count => interceptor.Execute(() => base.Service.CountKeywordsByCriteria(nameFilter, group.Id));

	public bool IsReadOnly => false;

	public Keyword this[string keyword] => GetKeyword(keyword);

	public KeywordCollectionImplWCF(SearchSettingGroup group, ServiceLocator<KeywordService> serviceLocator, string filter)
		: base(serviceLocator)
	{
		this.group = group;
		nameFilter = filter;
	}

	public KeywordCollectionImplWCF(SearchSettingGroup group, ServiceLocator<KeywordService> serviceLocator)
		: this(group, serviceLocator, null)
	{
	}

	public IEnumerator<Keyword> GetEnumerator()
	{
		return GetEnumerator(0, int.MaxValue);
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	public void Add(Keyword keyword)
	{
		KeywordDTO dto = dtoFactory.CreateKeywordDTO(keyword);
		KeywordDTO dto2 = interceptor.Execute(() => base.Service.AddKeyword(dto));
		keyword = domainObjectFactory.CreateKeyword(serviceLocator, dto2);
	}

	public void Clear()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.RemoveKeywordsByCriteria(nameFilter, group.Id);
		});
	}

	public bool Contains(Keyword keyword)
	{
		return ContainsKeyword(keyword.Term);
	}

	public void CopyTo(Keyword[] array, int arrayIndex)
	{
		throw new AdminException(ErrorCodeRes.KeywordInvalidOperationError, "CopyTo");
	}

	public bool Remove(Keyword keyword)
	{
		if (Contains(keyword))
		{
			RemoveKeyword(keyword.Term);
			return true;
		}
		return false;
	}

	public IEnumerator<Keyword> GetEnumerator(int offset, int count)
	{
		return GetEnumerator(KeywordSortField.Term, SortDirection.Ascending, offset, count);
	}

	public IEnumerator<Keyword> GetEnumerator(KeywordSortField sortField)
	{
		return GetEnumerator(sortField, SortDirection.Ascending);
	}

	public IEnumerator<Keyword> GetEnumerator(SortDirection sortDirection)
	{
		return GetEnumerator(KeywordSortField.Term, sortDirection);
	}

	public IEnumerator<Keyword> GetEnumerator(KeywordSortField sortField, SortDirection sortDirection)
	{
		return GetEnumerator(sortField, sortDirection, 0, int.MaxValue);
	}

	public IEnumerator<Keyword> GetEnumerator(KeywordSortField sortField, SortDirection sortDirection, int offset, int count)
	{
		if (offset < 0)
		{
			throw new ArgumentOutOfRangeException("The requested offset is " + offset + ", but cannot be negative");
		}
		if (count < 0)
		{
			throw new ArgumentOutOfRangeException("The requested count is " + count + ", but cannot be negative");
		}
		List<Keyword> list = new List<Keyword>();
		int num = count / 100;
		int remaining = count % 100;
		int actualIterations = 0;
		bool flag = false;
		int i;
		for (i = 0; i < num; i++)
		{
			IList<KeywordDTO> list2 = interceptor.Execute(() => base.Service.GetKeywordPagedResult(sortField, sortDirection, offset + i * 100, 100, nameFilter, group.Id));
			foreach (KeywordDTO item in list2)
			{
				list.Add(domainObjectFactory.CreateKeyword(serviceLocator, item));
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
			IList<KeywordDTO> list3 = interceptor.Execute(() => base.Service.GetKeywordPagedResult(sortField, sortDirection, offset + actualIterations * 100, remaining, nameFilter, group.Id));
			foreach (KeywordDTO item2 in list3)
			{
				list.Add(domainObjectFactory.CreateKeyword(serviceLocator, item2));
			}
		}
		return list.GetEnumerator();
	}

	public Keyword GetKeyword(string keyword)
	{
		if (keyword == null)
		{
			throw new ArgumentNullException("The keyword cannot be null");
		}
		KeywordDTO keywordDTO = interceptor.Execute(() => base.Service.GetKeywordByCriteria(nameFilter, keyword, group.Id));
		if (keywordDTO == null)
		{
			return null;
		}
		return domainObjectFactory.CreateKeyword(serviceLocator, keywordDTO);
	}

	public Keyword AddKeyword(string keyword)
	{
		return AddKeyword(keyword, null);
	}

	public Keyword AddKeyword(string keyword, string description)
	{
		if (keyword == null)
		{
			throw new ArgumentNullException("The keyword cannot be null");
		}
		KeywordDTO dto = dtoFactory.CreateKeywordDTO(keyword, description, dtoFactory.CreateSearchSettingGroupDTO(group.Id));
		KeywordDTO dto2 = interceptor.Execute(() => base.Service.AddKeyword(dto));
		return domainObjectFactory.CreateKeyword(serviceLocator, dto2);
	}

	public bool ContainsKeyword(string keyword)
	{
		if (keyword == null)
		{
			throw new ArgumentNullException("The keyword cannot be null");
		}
		return interceptor.Execute(() => base.Service.GetKeywordByCriteria(nameFilter, keyword, group.Id) != null);
	}

	public void RemoveKeyword(string keyword)
	{
		if (keyword == null)
		{
			throw new ArgumentNullException("The keyword cannot be null");
		}
		interceptor.ExecuteVoid(delegate
		{
			base.Service.RemoveKeywordByCriteria(keyword, group.Id);
		});
	}

	internal Keyword GetEmptyKeyword()
	{
		KeywordDTO keywordDTO = interceptor.Execute(() => base.Service.GetEmptyKeyword(group.Id));
		if (keywordDTO != null)
		{
			return domainObjectFactory.CreateKeyword(serviceLocator, keywordDTO);
		}
		return null;
	}
}
