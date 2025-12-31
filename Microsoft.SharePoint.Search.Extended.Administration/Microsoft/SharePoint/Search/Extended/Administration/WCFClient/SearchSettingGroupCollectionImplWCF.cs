using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

internal class SearchSettingGroupCollectionImplWCF : ServiceClient<ServiceLocator<KeywordService>, KeywordService>, SearchSettingGroupCollection, ICollection<SearchSettingGroup>, IEnumerable<SearchSettingGroup>, IEnumerable
{
	public DateTime LastChangedTime => interceptor.Execute(() => base.Service.GetKeywordLastChangedTime());

	public int Count => interceptor.Execute(() => base.Service.CountSearchSettingGroups());

	public bool IsReadOnly => false;

	public SearchSettingGroup this[string groupName] => GetSearchSettingGroup(groupName);

	public SearchSettingGroupCollectionImplWCF(ServiceLocator<KeywordService> serviceLocator)
		: base(serviceLocator)
	{
	}

	public SearchSettingGroup AddSearchSettingGroup(string groupName)
	{
		return AddSearchSettingGroup(groupName, null);
	}

	public SearchSettingGroup AddSearchSettingGroup(string groupName, string description)
	{
		if (groupName == null)
		{
			throw new ArgumentNullException("The search setting group name cannot be null");
		}
		SearchSettingGroupDTO searchSettingGroupDTO = interceptor.Execute(() => base.Service.AddSearchSettingGroup(groupName, description));
		return domainObjectFactory.CreateSearchSettingGroup(serviceLocator, searchSettingGroupDTO);
	}

	public SearchSettingGroup GetSearchSettingGroup(string groupName)
	{
		if (groupName == null)
		{
			throw new ArgumentNullException("The search setting group name cannot be null");
		}
		SearchSettingGroupDTO searchSettingGroupDTO = interceptor.Execute(() => base.Service.GetNamedSearchSettingGroup(groupName));
		return domainObjectFactory.CreateSearchSettingGroup(serviceLocator, searchSettingGroupDTO);
	}

	public IEnumerator<SearchSettingGroup> GetEnumerator()
	{
		IList<SearchSettingGroup> list = new List<SearchSettingGroup>();
		IList<SearchSettingGroupDTO> list2 = interceptor.Execute(() => base.Service.GetSearchSettingGroups());
		foreach (SearchSettingGroupDTO item in list2)
		{
			list.Add(domainObjectFactory.CreateSearchSettingGroup(serviceLocator, item));
		}
		return list.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	public void Add(SearchSettingGroup group)
	{
		group = AddSearchSettingGroup(group.Name, group.Description);
	}

	public void Clear()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.RemoveSearchSettingGroups();
		});
	}

	public bool Contains(SearchSettingGroup group)
	{
		return ContainsSearchSettingGroup(group.Name);
	}

	public void CopyTo(SearchSettingGroup[] array, int arrayIndex)
	{
		throw new AdminException(ErrorCodeRes.KeywordInvalidOperationError, "CopyTo");
	}

	public bool Remove(SearchSettingGroup group)
	{
		if (Contains(group))
		{
			RemoveSearchSettingGroupById(group.Id);
			return true;
		}
		return false;
	}

	public bool ContainsSearchSettingGroup(string groupName)
	{
		if (groupName == null)
		{
			throw new ArgumentNullException("The search setting group name cannot be null");
		}
		return GetSearchSettingGroup(groupName) != null;
	}

	public void RemoveSearchSettingGroup(string name)
	{
		if (name == null)
		{
			throw new ArgumentNullException("The search setting group name cannot be null");
		}
		interceptor.ExecuteVoid(delegate
		{
			base.Service.RemoveNamedSearchSettingGroup(name);
		});
	}

	public void RemoveSearchSettingGroupById(long groupId)
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.RemoveSearchSettingGroupById(groupId);
		});
	}
}
