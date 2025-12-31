using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Linq.ObjectChangeConflict" /> objects.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ChangeConflictCollection : ICollection<ObjectChangeConflict>, IEnumerable<ObjectChangeConflict>, ICollection, IEnumerable
{
	private List<ObjectChangeConflict> conflictItems;

	/// <summary>Returns the total number of discrepancies in the collection.</summary>
	/// <returns>A <see cref="T:System.Int32" /> that represents the total number of items in the collection.</returns>
	public int Count => conflictItems.Count;

	/// <summary>Not implemented.</summary>
	/// <exception cref="T:System.NotImplementedException">This property is accessed.</exception>
	bool ICollection<ObjectChangeConflict>.IsReadOnly
	{
		get
		{
			ULS.SendTraceTag(6875076u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "ChangeConflictCollection.IsReadOnly is not supported");
			throw new NotImplementedException();
		}
	}

	/// <summary>Not implemented.</summary>
	/// <exception cref="T:System.NotImplementedException">This property is accessed.</exception>
	bool ICollection.IsSynchronized
	{
		get
		{
			ULS.SendTraceTag(6875077u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "ChangeConflictCollection.IsSynchronized is not implemented");
			throw new NotImplementedException();
		}
	}

	/// <summary>Not implemented.</summary>
	/// <exception cref="T:System.NotImplementedException">This property is accessed.</exception>
	object ICollection.SyncRoot
	{
		get
		{
			ULS.SendTraceTag(6875078u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "ChangeConflictCollection.SyncRoot is not implemented");
			throw new NotImplementedException();
		}
	}

	internal ChangeConflictCollection()
	{
		conflictItems = new List<ObjectChangeConflict>();
	}

	public void Add(ObjectChangeConflict item)
	{
		conflictItems.Add(item);
	}

	/// <summary>Deletes all members of the collection.</summary>
	public void Clear()
	{
		conflictItems.Clear();
	}

	/// <summary>Determines whether the specified object is in the collection.</summary>
	/// <returns>true, if the object is in the collection; otherwise false.</returns>
	/// <param name="item">The conflict object for a particular list item.</param>
	public bool Contains(ObjectChangeConflict item)
	{
		return conflictItems.Contains(item);
	}

	/// <summary>Copies the members of the collection into the specified array beginning at the specified zero-based index of the target array.</summary>
	/// <param name="array">The target array.</param>
	/// <param name="arrayIndex">The zero-based point in the target array at which copying begins. </param>
	public void CopyTo(ObjectChangeConflict[] array, int arrayIndex)
	{
		conflictItems.CopyTo(array, arrayIndex);
	}

	/// <summary>Removes the first instance of the specified conflict object from the collection.</summary>
	/// <returns>true, if the object was removed; false if it was not or if it was not in the collection.</returns>
	/// <param name="item">The object that is removed.</param>
	public bool Remove(ObjectChangeConflict item)
	{
		return conflictItems.Remove(item);
	}

	/// <summary>Returns an enumerator that can be used to iterate through the collection.</summary>
	/// <returns>An <see cref="T:System.Collections.Generic.IEnumerator`1" /> object that can be used to iterate through the collection.</returns>
	public IEnumerator<ObjectChangeConflict> GetEnumerator()
	{
		return conflictItems.GetEnumerator();
	}

	/// <summary>This implementation simply calls <see cref="M:Microsoft.SharePoint.Linq.ChangeConflictCollection.GetEnumerator" />.</summary>
	/// <returns>A <see cref="T:System.Collections.IEnumerator" /> that can be used to iterate the collection.</returns>
	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	/// <summary>Copies the members of the collection into the specified array beginning at the specified zero-based index of the target array.</summary>
	/// <param name="array">The target array.</param>
	/// <param name="index">The zero-based point in the target array at which copying begins.</param>
	void ICollection.CopyTo(Array array, int index)
	{
		conflictItems.ToArray().CopyTo(array, index);
	}

	/// <summary>Resolves all the concurrency conflicts in the collection.</summary>
	public void ResolveAll()
	{
		ResolveAll(RefreshMode.KeepChanges);
	}

	/// <summary>Resolves all the concurrency conflicts in the collection using the specified refresh mode.</summary>
	/// <param name="refreshMode">A value that specifies how to resolve the conflict.</param>
	public void ResolveAll(RefreshMode refreshMode)
	{
		ResolveAll(refreshMode, autoResolveDeletes: true);
	}

	/// <summary>Resolves all the concurrency conflicts in the collection using the specified refresh mode and the specified resolution of deleted items.</summary>
	/// <param name="refreshMode">A value that specifies how to resolve the conflict.</param>
	/// <param name="autoResolveDeletes">true to treat the conflict as resolved if the list item being changed has been deleted from the database; false to throw InvalidOperationException if the list item being changed has been deleted from the database</param>
	/// <exception cref="T:System.InvalidOperationException">
	///   <paramref name="autoResolveDeletes" /> is false and the list item being updated has been deleted from the database.</exception>
	public void ResolveAll(RefreshMode refreshMode, bool autoResolveDeletes)
	{
		foreach (ObjectChangeConflict conflictItem in conflictItems)
		{
			conflictItem.Resolve(refreshMode, autoResolveDeletes);
		}
	}
}
