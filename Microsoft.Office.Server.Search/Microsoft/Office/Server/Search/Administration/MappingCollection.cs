using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.Search.Administration.Mapping" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class MappingCollection : IEnumerable<Mapping>, IEnumerable
{
	internal List<Mapping> mappings;

	internal ManagedProperty parent;

	public int Count => mappings.Count;

	/// <param name="i"></param>
	public Mapping this[int i]
	{
		get
		{
			if (mappings[i].parent == null)
			{
				mappings[i].parent = this;
			}
			return mappings[i];
		}
		set
		{
			mappings[i] = value;
		}
	}

	public MappingCollection()
	{
		mappings = new List<Mapping>();
	}

	/// <param name="mapping"></param>
	public void Add(Mapping mapping)
	{
		if (!Contains(mapping))
		{
			mappings.Add(mapping);
			mapping.parent = this;
		}
	}

	public void Clear()
	{
		mappings.Clear();
	}

	/// <param name="mapping"></param>
	public bool Contains(Mapping mapping)
	{
		if (mapping == null)
		{
			throw new ArgumentNullException("mapping");
		}
		return mappings.Any(mapping.Equals);
	}

	/// <param name="mapping"></param>
	public int IndexOf(Mapping mapping)
	{
		return mappings.IndexOf(mapping);
	}

	/// <param name="i"></param>
	/// <param name="mapping"></param>
	public void Insert(int i, Mapping mapping)
	{
		mappings.Insert(i, mapping);
		mapping.parent = this;
	}

	/// <param name="mapping"></param>
	public bool Remove(Mapping mapping)
	{
		return mappings.Remove(mapping);
	}

	/// <param name="i"></param>
	public void RemoveAt(int i)
	{
		mappings.RemoveAt(i);
	}

	public IEnumerator<Mapping> GetEnumerator()
	{
		return mappings.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}
}
