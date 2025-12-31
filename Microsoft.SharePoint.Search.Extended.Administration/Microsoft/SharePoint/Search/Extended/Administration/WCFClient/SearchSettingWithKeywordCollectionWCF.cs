using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

internal class SearchSettingWithKeywordCollectionWCF<T> : ServiceClient<ServiceLocator<KeywordService>, KeywordService>, ICollection<T>, IEnumerable<T>, IEnumerable where T : SearchSetting
{
	protected readonly SearchSettingGroup group;

	protected readonly string nameFilter;

	protected readonly bool global;

	protected readonly Context contextFilter;

	private static readonly KeywordItemType itemType = KeywordItemTypeToCodeMapper.ItemTypeOf(typeof(T));

	public int Count
	{
		get
		{
			if (contextFilter != null)
			{
				return interceptor.Execute(() => base.Service.CountSearchSettingsForContext(contextFilter.Id));
			}
			return interceptor.Execute(() => base.Service.CountSearchSettingsForGroupByCriteria(group.Id, itemType, nameFilter, global));
		}
	}

	public bool IsReadOnly => true;

	public SearchSettingWithKeywordCollectionWCF(SearchSettingGroup group, ServiceLocator<KeywordService> cx, string filter, bool global)
		: this(group, cx, filter, global, (Context)null)
	{
	}

	public SearchSettingWithKeywordCollectionWCF(SearchSettingGroup group, ServiceLocator<KeywordService> cx, string filter, bool global, Context context)
		: base(cx)
	{
		nameFilter = filter;
		this.group = group;
		this.global = global;
		contextFilter = context;
	}

	public void Add(T item)
	{
		throw new AdminException(ErrorCodeRes.KeywordInvalidOperationError, "Add");
	}

	public void Clear()
	{
		if (IsReadOnly)
		{
			throw new AdminException(ErrorCodeRes.KeywordInvalidOperationError, "Clear");
		}
		if (itemType.Equals(KeywordItemType.SearchSetting))
		{
			throw new AdminException(ErrorCodeRes.KeywordInvalidOperationError, "Clear");
		}
		interceptor.ExecuteVoid(delegate
		{
			base.Service.RemoveSearchSettingsFromGroupByCriteria(group.Id, itemType, nameFilter, global);
		});
	}

	public bool Contains(T item)
	{
		if (nameFilter != null && !item.Name.StartsWith(nameFilter))
		{
			return false;
		}
		if (!global && item.Keyword.Term.Equals("__no_keyword__"))
		{
			return false;
		}
		long? contextId = ((contextFilter != null) ? new long?(contextFilter.Id) : ((long?)null));
		return interceptor.Execute(() => base.Service.ContainsSearchSettingById(item.Id, contextId));
	}

	public void CopyTo(T[] array, int arrayIndex)
	{
		throw new AdminException(ErrorCodeRes.KeywordInvalidOperationError, "CopyTo");
	}

	public bool Remove(T item)
	{
		if (IsReadOnly)
		{
			throw new AdminException(ErrorCodeRes.KeywordInvalidOperationError, "Remove");
		}
		if (nameFilter != null && !item.Name.StartsWith(nameFilter))
		{
			return false;
		}
		if (!global && item.Keyword.Term.Equals("__no_keyword__"))
		{
			return false;
		}
		return interceptor.Execute(() => base.Service.RemoveSearchSetting(item.Id));
	}

	public IEnumerator<T> GetEnumerator(int offset, int count)
	{
		IList<T> list = new List<T>();
		long? contextId = ((contextFilter != null) ? new long?(contextFilter.Id) : ((long?)null));
		IList<SearchSettingDTO> list2 = interceptor.Execute(() => base.Service.GetSearchSettingPagedResult(group.Id, SearchSettingSortField.Name, SortDirection.Ascending, offset, count, nameFilter, global, itemType, contextId));
		foreach (SearchSettingDTO item in list2)
		{
			list.Add((T)domainObjectFactory.CreateSearchSetting(item, serviceLocator, group));
		}
		return list.GetEnumerator();
	}

	public IEnumerator<T> GetEnumerator()
	{
		return GetEnumerator(0, int.MaxValue);
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}
}
