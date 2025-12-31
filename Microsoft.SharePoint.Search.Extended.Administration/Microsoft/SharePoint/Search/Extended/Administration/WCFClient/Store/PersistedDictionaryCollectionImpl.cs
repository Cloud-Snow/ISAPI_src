using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Store;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient.Store;

internal class PersistedDictionaryCollectionImpl : ServiceClient<ServiceLocator<PersistedDictionaryService>, PersistedDictionaryService>, PersistedDictionaryCollection, ICollection<PersistedDictionary>, IEnumerable<PersistedDictionary>, IEnumerable
{
	public int Count => interceptor.Execute(() => base.Service.Count());

	public bool IsReadOnly => false;

	public PersistedDictionary this[string storeName]
	{
		get
		{
			Func<PersistedDictionary> target = delegate
			{
				if (!base.Service.Contains(storeName))
				{
					throw new ArgumentException("No store exists: " + storeName);
				}
				return new PersistedDictionaryImpl(serviceLocator, storeName);
			};
			return interceptor.Execute(target);
		}
	}

	public PersistedDictionaryCollectionImpl(ServiceLocator<PersistedDictionaryService> serviceLocator)
		: base(serviceLocator)
	{
	}

	public IEnumerator<PersistedDictionary> GetEnumerator()
	{
		Func<IEnumerator<PersistedDictionary>> target = delegate
		{
			ICollection<string> all = base.Service.GetAll();
			IList<PersistedDictionary> list = new List<PersistedDictionary>();
			foreach (string item in all)
			{
				list.Add(new PersistedDictionaryImpl(serviceLocator, item));
			}
			return list.GetEnumerator();
		};
		return interceptor.Execute(target);
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	public void Add(PersistedDictionary item)
	{
		Action target = delegate
		{
			base.Service.Add(item.Name);
			foreach (KeyValuePair<string, string> item2 in item)
			{
				base.Service.AddEntry(item.Name, item2);
			}
		};
		interceptor.ExecuteVoid(target);
	}

	public void Clear()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.RemoveAll();
		});
	}

	public bool Contains(PersistedDictionary item)
	{
		return interceptor.Execute(() => base.Service.Contains(item.Name));
	}

	public void CopyTo(PersistedDictionary[] array, int arrayIndex)
	{
		throw new NotImplementedException();
	}

	public bool Remove(PersistedDictionary item)
	{
		return interceptor.Execute(() => base.Service.Remove(item.Name));
	}

	public bool Contains(string storeName)
	{
		if (storeName == null)
		{
			throw new ArgumentNullException("The name of the store cannot be null");
		}
		return interceptor.Execute(() => base.Service.Contains(storeName));
	}

	public PersistedDictionary Add(string storeName)
	{
		if (storeName == null)
		{
			throw new ArgumentNullException("The name of the store cannot be null");
		}
		interceptor.ExecuteVoid(delegate
		{
			base.Service.Add(storeName);
		});
		return new PersistedDictionaryImpl(serviceLocator, storeName);
	}

	public bool Remove(string storeName)
	{
		if (storeName == null)
		{
			throw new ArgumentNullException("The name of the store cannot be null");
		}
		return interceptor.Execute(() => base.Service.Remove(storeName));
	}

	public IEnumerator<PersistedDictionary> GetEnumerator(SortField sortField, SortDirection direction, int offset, int count)
	{
		if (offset < 0)
		{
			throw new ArgumentOutOfRangeException("The requested offset is " + offset + ", but cannot be negative");
		}
		if (count < 0)
		{
			throw new ArgumentOutOfRangeException("The requested count is " + count + ", but cannot be negative");
		}
		List<PersistedDictionary> list = new List<PersistedDictionary>();
		ICollection<string> collection = interceptor.Execute(() => base.Service.Get(sortField, direction, offset, count));
		foreach (string item in collection)
		{
			list.Add(new PersistedDictionaryImpl(serviceLocator, item));
		}
		return list.GetEnumerator();
	}
}
