using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[DataContract]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class BaseInfoCollection<T> : IEnumerable<T>, IEnumerable where T : BaseInfo
{
	[DataMember]
	private readonly Dictionary<string, T> dictionary = new Dictionary<string, T>();

	protected Dictionary<string, T> Dictionary => dictionary;

	[DataMember]
	public string LastItemName { get; set; }

	public T this[string name]
	{
		get
		{
			if (dictionary.ContainsKey(name))
			{
				return dictionary[name];
			}
			throw new KeyNotFoundException(name);
		}
	}

	public BaseInfoCollection()
	{
	}

	public BaseInfoCollection(IEnumerable<T> enumerable)
	{
		if (enumerable == null)
		{
			throw new ArgumentNullException("enumerable");
		}
		foreach (T item in enumerable)
		{
			Add(item);
		}
	}

	internal void Add(T item)
	{
		dictionary.Add(item.Name, item);
		LastItemName = item.Name;
	}

	internal void AddRange(IEnumerable<T> items)
	{
		foreach (T item in items)
		{
			Add(item);
		}
	}

	public int Count()
	{
		return dictionary.Count();
	}

	public bool Contains(string name)
	{
		return dictionary.ContainsKey(name);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator<T> GetEnumerator()
	{
		return dictionary.Values.GetEnumerator();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	IEnumerator IEnumerable.GetEnumerator()
	{
		return dictionary.GetEnumerator();
	}
}
