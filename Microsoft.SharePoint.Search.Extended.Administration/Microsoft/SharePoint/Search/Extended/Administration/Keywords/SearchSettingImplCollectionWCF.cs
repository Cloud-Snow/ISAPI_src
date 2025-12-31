using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal abstract class SearchSettingImplCollectionWCF<T> : ServiceClient<ServiceLocator<KeywordService>, KeywordService>, ICollection<T>, IEnumerable<T>, IEnumerable where T : SearchSetting
{
	protected Keyword keyword;

	protected readonly string filter;

	private static readonly KeywordItemType itemType = KeywordItemTypeToCodeMapper.ItemTypeOf(typeof(T));

	public virtual T this[string name] => GetSearchSetting(name);

	public virtual int Count => interceptor.Execute(() => base.Service.CountSearchSettingsByCriteria(keyword.Id, itemType, filter));

	public bool IsReadOnly => false;

	protected SearchSettingImplCollectionWCF(Keyword keyword, ServiceLocator<KeywordService> serviceLocator)
		: base(serviceLocator)
	{
		this.keyword = keyword;
	}

	protected SearchSettingImplCollectionWCF(Keyword keyword, ServiceLocator<KeywordService> serviceLocator, string filter)
		: base(serviceLocator)
	{
		this.filter = filter;
		this.keyword = keyword;
	}

	public T GetSearchSetting(string name)
	{
		if (filter != null && !name.Contains(filter))
		{
			return default(T);
		}
		return (T)RetrieveSearchSetting(name, keyword.Id, itemType);
	}

	private SearchSetting RetrieveSearchSetting(string name, long id, KeywordItemType type)
	{
		SearchSettingDTO searchSettingDTO = interceptor.Execute(() => base.Service.GetSearchSettingByNameAndType(name, id, type));
		if (searchSettingDTO == null)
		{
			return null;
		}
		return domainObjectFactory.CreateSearchSetting(searchSettingDTO, serviceLocator, keyword);
	}

	protected SearchSettingDTO AddSearchSetting(SearchSettingDTO searchSetting, long? contextid)
	{
		if (filter != null && !searchSetting.Name.Contains(filter))
		{
			throw new AdminException(ErrorCodeRes.KeywordAddToFilteredCollectionError, searchSetting.Name, filter);
		}
		SearchSettingDTO searchSettingDTO = interceptor.Execute(() => base.Service.AddSearchSetting(searchSetting, contextid));
		keyword.LastChanged = searchSettingDTO.LastChanged.ToLocalTime();
		return searchSettingDTO;
	}

	public virtual DateTime? RemoveSearchSetting(string name)
	{
		if (filter != null && !name.Contains(filter))
		{
			return null;
		}
		DateTime? dateTime = interceptor.Execute(() => base.Service.RemoveNamedSearchSettingByType(name, keyword.Id, itemType));
		if (dateTime.HasValue)
		{
			DateTime dateTime2 = dateTime.Value.ToLocalTime();
			keyword.LastChanged = dateTime2;
			return dateTime2;
		}
		return null;
	}

	public bool ContainsSearchSetting(string name)
	{
		if (filter != null && !name.Contains(filter))
		{
			return false;
		}
		return interceptor.Execute(() => base.Service.ContainsSearchSettingByCriteria(name, keyword.Id, itemType));
	}

	public virtual void Add(T ss)
	{
		if (filter != null && !ss.Name.Contains(filter))
		{
			throw new AdminException(ErrorCodeRes.KeywordAddToFilteredCollectionError, ss.Name, filter);
		}
		if (ss.Keyword != null && !ss.Keyword.Equals(keyword))
		{
			throw new AdminException(ErrorCodeRes.KeywordInvalidOperationError);
		}
		SearchSettingDTO searchSettingDTO = base.Service.AddSearchSetting(dtoFactory.CreateSearchSettingDTO(ss), null);
		((KeywordImplWCF)keyword).LastChanged = searchSettingDTO.LastChanged.ToLocalTime();
	}

	public virtual void Clear()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.RemoveSearchSettingsByCriteria(keyword.Id, itemType, filter);
		});
	}

	public virtual bool Contains(T ss)
	{
		if (filter != null && !ss.Name.Contains(filter))
		{
			return false;
		}
		if (ss.Keyword.Equals(keyword))
		{
			return interceptor.Execute(() => base.Service.ContainsSearchSettingById(ss.Id, null));
		}
		return false;
	}

	public void CopyTo(T[] array, int arrayIndex)
	{
		throw new AdminException(ErrorCodeRes.KeywordInvalidOperationError, "CopyTo");
	}

	public virtual bool Remove(T item)
	{
		if (filter != null && !item.Name.Contains(filter))
		{
			return false;
		}
		if (item.Keyword.Equals(keyword))
		{
			return interceptor.Execute(() => base.Service.RemoveSearchSetting(item.Id));
		}
		return false;
	}

	public abstract IEnumerator<T> GetEnumerator();

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}
}
