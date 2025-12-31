using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Base class for public collections.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class CollectionBase : IEnumerable
{
	private int version;

	private SPBaseCollection collection;

	/// <summary>Gets the number of items in the collection.</summary>
	/// <returns>Integer representing the number of items in the collection.</returns>
	public int Count => InternalCollection.Count;

	internal int Version => version;

	internal SPBaseCollection InternalCollection
	{
		get
		{
			return collection;
		}
		set
		{
			MarkAsModified();
			collection = value;
		}
	}

	private CollectionBase()
	{
	}

	internal CollectionBase(SPBaseCollection baseCollection)
	{
		InternalCollection = baseCollection;
		version = 1;
	}

	/// <summary>Returns an enumerator that can iterate through this CollectionBase instance.</summary>
	/// <returns>An IEnumerator interface used to iterate the CollectionBase object.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator GetEnumerator()
	{
		return new StandardEnumerator(this);
	}

	internal abstract object GetItem(int index);

	internal void MarkAsModified()
	{
		checked
		{
			version++;
		}
	}
}
/// <summary>Creates a generic class for all public generic collections.</summary>
/// <typeparam name="T"></typeparam>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class CollectionBase<T> : IEnumerable<T>, ICollection, IEnumerable where T : class
{
	private int version;

	private SPBaseCollection collection;

	/// <summary>Gets the item at the specified <paramref name="index" />.</summary>
	/// <param name="index">Zero-based index of the item to get.</param>
	/// <exception cref="T:System.ArgumentOutOfRangeException">
	///   <paramref name="Index" /> is less than zero, or index is equal to or greater than Count.</exception>
	public T this[int index]
	{
		get
		{
			if (index < 0 || index > checked(Count - 1))
			{
				throw new ArgumentOutOfRangeException("index");
			}
			return GetItem(index);
		}
	}

	/// <summary>Gets the number of items in the collection.</summary>
	/// <returns>An integer that represents the number of items in the collection.</returns>
	public int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return InternalCollection.Count;
		}
	}

	/// <summary>Gets whether the collection is synchronized.</summary>
	/// <returns>true if the access to the collection is synchronized; otherwise, false.</returns>
	public bool IsSynchronized
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return ((ICollection)InternalCollection).IsSynchronized;
		}
	}

	/// <summary>Gets the object that can be used to synchronize access to this collection.</summary>
	/// <returns>SyncRoot object for this collection.</returns>
	public object SyncRoot
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return ((ICollection)InternalCollection).SyncRoot;
		}
	}

	internal int Version => version;

	internal SPBaseCollection InternalCollection
	{
		get
		{
			return collection;
		}
		set
		{
			MarkAsModified();
			collection = value;
		}
	}

	internal CollectionBase()
	{
	}

	internal CollectionBase(SPBaseCollection baseCollection)
	{
		InternalCollection = baseCollection;
		version = 1;
	}

	/// <summary>Returns a generic enumerator that can iterate through this generic CollectionBase instance.</summary>
	/// <returns>A System.Collections.IEnumerator for iterating this CollectionBase instance.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator<T> GetEnumerator()
	{
		return new StandardEnumerator<T>(this);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	/// <summary>Copies the internal collection to the specified array, starting at the specified index.</summary>
	/// <param name="array">One-dimensional array that is the destination of the elements copied from the ICollection interface. The array must have zero-based indexing.</param>
	/// <param name="index">Index in the array at which copying begins.</param>
	/// <exception cref="T:System.ArgumentException">The array is not large enough to hold copied data. The number of elements in the source ICollection interface is greater than the available space from the index to the end of the destination array</exception>
	/// <exception cref="T:System.ArgumentNullException">Occurs if array is null.</exception>
	/// <exception cref="T:System.ArgumentOutOfRangeException">Occurs if the index is less than zero.</exception>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void CopyTo(Array array, int index)
	{
		CommonUtilities.ConfirmNotNull(array, "array");
		if (index < 0)
		{
			throw new ArgumentOutOfRangeException("index");
		}
		checked
		{
			if (Count + index > array.Length)
			{
				throw new ArgumentException("ErrorArrayNotLargeEnough", "array");
			}
			T[] array2 = (T[])array;
			foreach (object item in InternalCollection)
			{
				array2[index] = CreateItemInstance(item);
				index++;
			}
		}
	}

	internal abstract T GetItem(int index);

	internal abstract T CreateItemInstance(object itemToWrap);

	internal void MarkAsModified()
	{
		checked
		{
			version++;
		}
	}

	internal void ValidateIndex(int index)
	{
		if (index < 0 || index >= InternalCollection.Count)
		{
			throw new ArgumentOutOfRangeException("index");
		}
	}
}
