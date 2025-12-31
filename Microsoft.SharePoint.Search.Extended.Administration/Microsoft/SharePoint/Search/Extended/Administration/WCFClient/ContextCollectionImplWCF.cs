using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

internal class ContextCollectionImplWCF : ServiceClient<ServiceLocator<KeywordService>, KeywordService>, ContextCollection, ICollection<Context>, IEnumerable<Context>, IEnumerable
{
	private readonly string filter;

	private readonly SearchSettingGroup group;

	private readonly SearchSetting owner;

	public int Count => interceptor.Execute(() => (owner != null) ? base.Service.CountContextsForSearchSetting(owner.Id) : base.Service.CountContextsByCriteria(filter, group.Id));

	public bool IsReadOnly => false;

	public Context this[string c] => GetContext(c);

	public ContextCollectionImplWCF(SearchSettingGroup group, ServiceLocator<KeywordService> serviceLocator, string filter, SearchSetting owner)
		: base(serviceLocator)
	{
		this.group = group;
		this.filter = filter;
		this.owner = owner;
	}

	public ContextCollectionImplWCF(SearchSettingGroup group, ServiceLocator<KeywordService> context, string filter)
		: this(group, context, filter, null)
	{
	}

	public ContextCollectionImplWCF(SearchSettingGroup group, ServiceLocator<KeywordService> context)
		: this(group, context, null)
	{
	}

	public void Add(Context c)
	{
		if (owner == null)
		{
			ContextDTO dto = dtoFactory.CreateContextDTO(c.Name, c.Description, dtoFactory.CreateSearchSettingGroupDTO(group.Id));
			ContextDTO added = interceptor.Execute(() => base.Service.AddContext(dto));
			c = domainObjectFactory.CreateContext(added, serviceLocator, group);
		}
		else
		{
			interceptor.ExecuteVoid(delegate
			{
				base.Service.AttachContextToSearchSetting(owner.Id, c.Id);
			});
		}
	}

	public void Clear()
	{
		Action target = delegate
		{
			if (owner == null)
			{
				base.Service.RemoveContextsByCriteria(filter, group.Id);
			}
			else
			{
				base.Service.DetachContextsFromSearchSetting(owner.Id);
			}
		};
		interceptor.ExecuteVoid(target);
	}

	public bool Contains(Context c)
	{
		return GetContext(c.Name) != null;
	}

	public void CopyTo(Context[] array, int arrayIndex)
	{
		throw new NotImplementedException();
	}

	public bool Remove(Context c)
	{
		if (Contains(c))
		{
			RemoveContext(c.Name);
			return true;
		}
		return false;
	}

	public Context GetContext(string c)
	{
		if (c == null)
		{
			throw new ArgumentNullException("The context name cannot be null");
		}
		Func<ContextDTO> target;
		if (owner == null)
		{
			if (filter != null && !c.Contains(filter))
			{
				return null;
			}
			target = () => base.Service.GetNamedContext(c, group.Id);
		}
		else
		{
			target = () => base.Service.GetNamedContextForSearchSetting(c, owner.Id);
		}
		ContextDTO contextDTO = interceptor.Execute(target);
		if (contextDTO == null)
		{
			return null;
		}
		return domainObjectFactory.CreateContext(contextDTO, serviceLocator, group);
	}

	public Context AddContext(string cx)
	{
		return AddContext(cx, null);
	}

	public Context AddContext(string c, string desc)
	{
		if (serviceLocator == null)
		{
			throw new ArgumentNullException("The context name cannot be null");
		}
		Func<ContextDTO> target = () => (owner != null) ? base.Service.AttachNamedContextToSearchSetting(owner.Id, c, group.Id) : base.Service.AddContext(dtoFactory.CreateContextDTO(c, desc, dtoFactory.CreateSearchSettingGroupDTO(group.Id)));
		return domainObjectFactory.CreateContext(interceptor.Execute(target), serviceLocator, group);
	}

	public void RemoveContext(string c)
	{
		if (c == null)
		{
			throw new ArgumentNullException("The context name cannot be null");
		}
		Action target;
		if (owner == null)
		{
			if (filter != null && !c.Contains(filter))
			{
				return;
			}
			target = delegate
			{
				base.Service.RemoveNamedContext(c, group.Id);
			};
		}
		else
		{
			target = delegate
			{
				base.Service.DetachNamedContextFromSearchSetting(owner.Id, c, group.Id);
			};
		}
		interceptor.ExecuteVoid(target);
	}

	public bool ContainsContext(string c)
	{
		if (c == null)
		{
			throw new ArgumentNullException("The context name cannot be null");
		}
		return GetContext(c) != null;
	}

	public IEnumerator<Context> GetEnumerator()
	{
		return GetEnumerator(ContextSortField.Name);
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	public IEnumerator<Context> GetEnumerator(ContextSortField sortField, SortDirection sortDirection)
	{
		return GetEnumerator(sortField, sortDirection, 0, int.MaxValue);
	}

	public IEnumerator<Context> GetEnumerator(ContextSortField sortField)
	{
		return GetEnumerator(sortField, SortDirection.Ascending);
	}

	public IEnumerator<Context> GetEnumerator(ContextSortField sortField, SortDirection sortDirection, int offset, int count)
	{
		if (offset < 0)
		{
			throw new ArgumentOutOfRangeException("The requested offset is " + offset + ", but cannot be negative");
		}
		if (count < 0)
		{
			throw new ArgumentOutOfRangeException("The requested count is " + count + ", but cannot be negative");
		}
		List<Context> list = new List<Context>();
		long ssid = ((owner == null) ? (-1) : owner.Id);
		int num = count / 100;
		int remaining = count % 100;
		int actualIterations = 0;
		bool flag = false;
		int i;
		for (i = 0; i < num; i++)
		{
			IList<ContextDTO> list2 = interceptor.Execute(() => base.Service.GetContextsPagedResult(group.Id, sortField, sortDirection, offset + i * 100, 100, filter, ssid));
			foreach (ContextDTO item in list2)
			{
				list.Add(domainObjectFactory.CreateContext(item, serviceLocator, group));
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
			IList<ContextDTO> list3 = interceptor.Execute(() => base.Service.GetContextsPagedResult(group.Id, sortField, sortDirection, offset + actualIterations * 100, remaining, filter, ssid));
			foreach (ContextDTO item2 in list3)
			{
				list.Add(domainObjectFactory.CreateContext(item2, serviceLocator, group));
			}
		}
		return list.GetEnumerator();
	}

	public IEnumerator<Context> GetEnumerator(int offset, int count)
	{
		return GetEnumerator(ContextSortField.Name, SortDirection.Ascending, offset, count);
	}
}
