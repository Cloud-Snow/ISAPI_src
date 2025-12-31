using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Store;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient.Store;

internal class PersistedDictionaryImpl : ServiceClient<ServiceLocator<PersistedDictionaryService>, PersistedDictionaryService>, PersistedDictionary, IDictionary<string, string>, ICollection<KeyValuePair<string, string>>, IEnumerable<KeyValuePair<string, string>>, IEnumerable
{
	private readonly string name;

	public int Count => interceptor.Execute(() => base.Service.CountEntries(name));

	public bool IsReadOnly => false;

	public string this[string key]
	{
		get
		{
			return interceptor.Execute(() => base.Service.GetEntryValue(name, key));
		}
		set
		{
			interceptor.ExecuteVoid(delegate
			{
				base.Service.SetEntryValue(name, key, value);
			});
		}
	}

	public ICollection<string> Keys => interceptor.Execute(() => base.Service.GetEntryKeys(name));

	public ICollection<string> Values => interceptor.Execute(() => base.Service.GetEntryValues(name));

	public string Name
	{
		get
		{
			return name;
		}
		set
		{
			interceptor.ExecuteVoid(delegate
			{
				base.Service.ChangeName(name, value);
			});
		}
	}

	public PersistedDictionaryImpl(ServiceLocator<PersistedDictionaryService> serviceLocator, string name)
		: base(serviceLocator)
	{
		this.name = name;
	}

	public IEnumerator<KeyValuePair<string, string>> GetEnumerator()
	{
		return interceptor.Execute(() => base.Service.GetAllEntries(name).GetEnumerator());
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	public void Add(KeyValuePair<string, string> item)
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.AddEntry(name, item);
		});
	}

	public void Clear()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.Clear(name);
		});
	}

	public bool Contains(KeyValuePair<string, string> item)
	{
		return interceptor.Execute(() => base.Service.ContainsEntry(name, item));
	}

	public void CopyTo(KeyValuePair<string, string>[] array, int arrayIndex)
	{
		throw new NotImplementedException();
	}

	public bool Remove(KeyValuePair<string, string> item)
	{
		return interceptor.Execute(() => base.Service.RemoveEntry(name, item));
	}

	public bool ContainsKey(string key)
	{
		return interceptor.Execute(() => base.Service.ContainsEntryKey(name, key));
	}

	public void Add(string key, string value)
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.AddEntry(name, new KeyValuePair<string, string>(key, value));
		});
	}

	public bool Remove(string key)
	{
		return interceptor.Execute(() => base.Service.RemoveEntryKey(name, key));
	}

	public bool TryGetValue(string key, out string value)
	{
		if (ContainsKey(key))
		{
			value = this[key];
			return true;
		}
		value = null;
		return false;
	}

	public IEnumerator<KeyValuePair<string, string>> GetEnumerator(SortDirection direction, int offset, int count)
	{
		if (offset < 0)
		{
			throw new ArgumentOutOfRangeException("The requested offset is " + offset + ", but cannot be negative");
		}
		if (count < 0)
		{
			throw new ArgumentOutOfRangeException("The requested count is " + count + ", but cannot be negative");
		}
		return interceptor.Execute(() => base.Service.GetEntries(name, direction, offset, count).GetEnumerator());
	}

	public bool IsDirty()
	{
		return interceptor.Execute(() => base.Service.IsDirty(name));
	}

	public void SetDirty()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.SetDirty(name);
		});
	}

	public ReadOnlyCollection<KeyValuePair<string, string>> GetEntriesAndSetClean()
	{
		return interceptor.Execute(() => base.Service.GetEntriesAndSetClean(name));
	}
}
