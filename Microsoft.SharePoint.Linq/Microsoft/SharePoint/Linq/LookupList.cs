using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

/// <summary>Represents the values of a Windows SharePoint Services "14" lookup field (column) that allows multiple values.</summary>
/// <typeparam name="T">The type of the members of the <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" />.</typeparam>
[DataContract]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class LookupList<T> : IList<T>, ICollection<T>, IEnumerable<T>, IEnumerable, ICloneable, IBaseLookupList
{
	private List<T> list;

	[DataMember]
	private List<T> List
	{
		get
		{
			if (list == null)
			{
				list = new List<T>();
			}
			return list;
		}
	}

	/// <summary>Gets or sets the item at the specified index.</summary>
	/// <param name="index">The index of the item.</param>
	public T this[int index]
	{
		get
		{
			return List[index];
		}
		set
		{
			if (this.OnChanging != null)
			{
				this.OnChanging(this, null);
			}
			List[index] = value;
			if (this.OnChanged != null)
			{
				this.OnChanged(this, null);
			}
		}
	}

	/// <summary>Gets the total number of items in the <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" />.</summary>
	/// <returns>A <see cref="T:System.Int32" /> that represents the number of items in the collection.</returns>
	public int Count => List.Count;

	bool ICollection<T>.IsReadOnly
	{
		get
		{
			ULS.SendTraceTag(6875297u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Not supported LookupList<T>.IsReadOnly");
			throw new NotImplementedException();
		}
	}

	/// <summary>Raised after a change to this <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" /> object.</summary>
	public event EventHandler OnChanged;

	/// <summary>Raised before a change to this <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" /> object.</summary>
	public event EventHandler OnChanging;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" /> class</summary>
	public LookupList()
	{
	}

	/// <summary>Replaces the entities currently associated with this <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" /> with the specified collection.</summary>
	/// <param name="items">The collection of items with which the current set is replaced.</param>
	public void Assign(IEnumerable<T> items)
	{
		Assign(items, fireEvents: true);
	}

	internal void Assign(IEnumerable<T> items, bool fireEvents)
	{
		if (fireEvents && this.OnChanging != null)
		{
			this.OnChanging(this, null);
		}
		List.Clear();
		if (items != null)
		{
			List.AddRange(items);
		}
		if (fireEvents && this.OnChanged != null)
		{
			this.OnChanged(this, null);
		}
	}

	/// <summary>Returns the zero-based index of the first occurrence of the specified entity in the <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" />.</summary>
	/// <returns>A <see cref="T:System.Int32" /> that represents the zero-based index of the specified item in the <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" />.</returns>
	/// <param name="item">The item whose index is returned.</param>
	public int IndexOf(T item)
	{
		return List.IndexOf(item);
	}

	/// <summary>Inserts a specified item into the <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" /> at the specified index.</summary>
	/// <param name="index">The point in the collection where the new entity is inserted.</param>
	/// <param name="item">The item that is inserted.</param>
	public void Insert(int index, T item)
	{
		Insert(index, item, fireEvents: true);
	}

	internal void Insert(int index, T item, bool fireEvents)
	{
		if (fireEvents && this.OnChanging != null)
		{
			this.OnChanging(this, null);
		}
		List.Insert(index, item);
		if (fireEvents && this.OnChanged != null)
		{
			this.OnChanged(this, null);
		}
	}

	/// <summary>Removes the item at the specified zero-based index of the <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" />.</summary>
	/// <param name="index">The zero-based index of the item that is removed.</param>
	public void RemoveAt(int index)
	{
		RemoveAt(index, fireEvents: true);
	}

	internal void RemoveAt(int index, bool fireEvents)
	{
		if (fireEvents && this.OnChanging != null)
		{
			this.OnChanging(this, null);
		}
		List.RemoveAt(index);
		if (fireEvents && this.OnChanged != null)
		{
			this.OnChanged(this, null);
		}
	}

	/// <summary>Adds the specified entity to the <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" />.</summary>
	/// <param name="item">The item that is added.</param>
	public void Add(T item)
	{
		Add(item, fireEvents: true);
	}

	internal void Add(T item, bool fireEvents)
	{
		Insert(List.Count, item, fireEvents);
	}

	/// <summary>Removes the specified item from the <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" />.</summary>
	/// <returns>true, if the item is successfully removed; false if it is not successfully removed or if it is not in the collection.</returns>
	/// <param name="item">The item that is removed.</param>
	public bool Remove(T item)
	{
		return Remove(item, fireEvents: true);
	}

	internal bool Remove(T item, bool fireEvents)
	{
		int num = List.IndexOf(item);
		if (-1 == num)
		{
			return false;
		}
		RemoveAt(num, fireEvents);
		return true;
	}

	/// <summary>Removes all entities from this <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" />.</summary>
	public void Clear()
	{
		if (this.OnChanging != null)
		{
			this.OnChanging(this, null);
		}
		List.Clear();
		if (this.OnChanged != null)
		{
			this.OnChanged(this, null);
		}
	}

	/// <summary>Indicates whether a specified entity is in the <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" />. </summary>
	/// <returns>true, if the item is present; false otherwise..</returns>
	/// <param name="item">The item whose presence is questioned.</param>
	public bool Contains(T item)
	{
		return List.Contains(item);
	}

	/// <summary>Copies the members of the <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" /> to the specified array beginning at the specified array index.</summary>
	/// <param name="array">The target array.</param>
	/// <param name="arrayIndex">The zero-based index in the array at which copying begins.</param>
	public void CopyTo(T[] array, int arrayIndex)
	{
		List.CopyTo(array, arrayIndex);
	}

	/// <summary>Returns an enumerator that iterates through the <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" />.</summary>
	/// <returns>A <see cref="T:System.Collections.Generic.IEnumerator`1" /> that can interate through the collection.</returns>
	public IEnumerator<T> GetEnumerator()
	{
		return List.GetEnumerator();
	}

	/// <summary>Returns an object that iterates the <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" />.</summary>
	/// <returns>An <see cref="T:System.Collections.IEnumerator" /> that can iterate the collection.</returns>
	IEnumerator IEnumerable.GetEnumerator()
	{
		return List.GetEnumerator();
	}

	/// <summary>Creates a shallow copy of the <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" />.</summary>
	/// <returns>A <see cref="T:System.Object" /> (castable to a <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" />) whose property values refer to the same objects as the property values of this <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" />.</returns>
	public object Clone()
	{
		LookupList<T> lookupList = new LookupList<T>();
		lookupList.List.AddRange(List);
		return lookupList;
	}

	bool IBaseLookupList.RemoveUntypedItem(object item, bool fireEvents)
	{
		return Remove((T)item, fireEvents);
	}

	IEnumerable<object> IBaseLookupList.GetUntypedItems()
	{
		return List.AsEnumerable<object>();
	}

	void IBaseLookupList.SetUntypedItems(IEnumerable<object> items, bool fireEvents)
	{
		Assign(items?.Cast<T>(), fireEvents);
	}

	void IBaseLookupList.AddUntypedItem(object item, bool fireEvents)
	{
		Add((T)item, fireEvents);
	}
}
