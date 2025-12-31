using System;
using System.Collections;
using System.Collections.Generic;

namespace Microsoft.Office.Server.Microfeed;

internal class ArrayDictionary<TKey, TValue> : IDictionary<TKey, IList<TValue>>, ICollection<KeyValuePair<TKey, IList<TValue>>>, IEnumerable<KeyValuePair<TKey, IList<TValue>>>, IEnumerable
{
	private IDictionary<TKey, IList<TValue>> m_internalDict;

	public ICollection<TKey> Keys => m_internalDict.Keys;

	public ICollection<IList<TValue>> Values => m_internalDict.Values;

	public IList<TValue> this[TKey key]
	{
		get
		{
			return this[key];
		}
		set
		{
			if (value == null)
			{
				return;
			}
			foreach (TValue item in value)
			{
				Add(key, item);
			}
		}
	}

	public int Count => m_internalDict.Count;

	public bool IsReadOnly => m_internalDict.IsReadOnly;

	public ArrayDictionary()
	{
		m_internalDict = new Dictionary<TKey, IList<TValue>>();
	}

	public void Add(TKey key, TValue value)
	{
		if (!m_internalDict.ContainsKey(key))
		{
			m_internalDict.Add(key, new List<TValue>());
		}
		m_internalDict[key].Add(value);
	}

	public void Add(TKey key, IList<TValue> value)
	{
		throw new NotImplementedException();
	}

	public bool ContainsKey(TKey key)
	{
		return m_internalDict.ContainsKey(key);
	}

	public bool Remove(TKey key)
	{
		return m_internalDict.Remove(key);
	}

	public bool TryGetValue(TKey key, out IList<TValue> value)
	{
		return m_internalDict.TryGetValue(key, out value);
	}

	public void Add(KeyValuePair<TKey, IList<TValue>> item)
	{
		m_internalDict.Add(item.Key, item.Value);
	}

	public void Clear()
	{
		m_internalDict.Clear();
	}

	public bool Contains(KeyValuePair<TKey, IList<TValue>> item)
	{
		return m_internalDict.Contains(item);
	}

	public void CopyTo(KeyValuePair<TKey, IList<TValue>>[] array, int arrayIndex)
	{
		m_internalDict.CopyTo(array, arrayIndex);
	}

	public bool Remove(KeyValuePair<TKey, IList<TValue>> item)
	{
		return m_internalDict.Remove(item);
	}

	public IEnumerator<KeyValuePair<TKey, IList<TValue>>> GetEnumerator()
	{
		return m_internalDict.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return m_internalDict.GetEnumerator();
	}
}
