using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Linq.Expressions;

namespace Microsoft.SharePoint.Client;

public abstract class ClientObjectCollection : ClientObject, IEnumerable
{
	public bool AreItemsAvailable => base.ObjectData.CollectionDataInited;

	public virtual int Count
	{
		get
		{
			ThrowIfCollectionNotInited();
			return Data.Count;
		}
	}

	private bool DataInited => base.ObjectData.CollectionDataInited;

	protected List<object> Data => base.ObjectData.CollectionData;

	protected ClientObjectCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		ThrowIfCollectionNotInited();
		int originalCount = Data.Count;
		for (int i = 0; i < Data.Count; i++)
		{
			if (originalCount != Data.Count)
			{
				throw new InvalidOperationException(Resources.GetString("CollectionModified"));
			}
			yield return GetItemAtIndex(i);
		}
	}

	protected object GetItemAtIndex(int i)
	{
		return Data[i];
	}

	internal void SetDataInited()
	{
		base.ObjectData.CollectionDataInited = true;
	}

	internal void ThrowIfCollectionNotInited()
	{
		if (!DataInited)
		{
			throw new CollectionNotInitializedException();
		}
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		if (peekedName == "_Child_Items_")
		{
			reader.ReadName();
			base.ObjectData.CollectionData = new List<object>();
			base.ObjectData.CollectionDataInited = true;
			object[] array = ReadChildItems(reader);
			if (array != null)
			{
				for (int i = 0; i < array.Length; i++)
				{
					if (array[i] is ClientObject clientObject)
					{
						clientObject.ParentCollection = this;
					}
					base.ObjectData.CollectionData.Add(array[i]);
				}
			}
			return true;
		}
		return base.InitOnePropertyFromJson(peekedName, reader);
	}

	internal virtual object[] ReadChildItems(JsonReader reader)
	{
		return reader.ReadObjectArray();
	}

	protected void AddChild(ClientObject obj)
	{
		Data.Add(obj);
		if (obj.ParentCollection == null)
		{
			obj.ParentCollection = this;
		}
		base.ObjectData.CollectionDataInited = true;
	}

	protected internal void RemoveChild(ClientObject obj)
	{
		if (base.ObjectData.CollectionData == null)
		{
			return;
		}
		ObjectPathIdentity objectPathIdentity = null;
		objectPathIdentity = obj.Path as ObjectPathIdentity;
		for (int num = base.ObjectData.CollectionData.Count - 1; num >= 0; num--)
		{
			ClientObject clientObject = null;
			ObjectPathIdentity objectPathIdentity2 = null;
			if (base.ObjectData.CollectionData[num] == obj)
			{
				if (((ClientObject)base.ObjectData.CollectionData[num]).ParentCollection == this)
				{
					((ClientObject)base.ObjectData.CollectionData[num]).ParentCollection = null;
				}
				base.ObjectData.CollectionData.RemoveAt(num);
			}
			else if (objectPathIdentity != null && base.ObjectData.CollectionData[num] is ClientObject { Path: ObjectPathIdentity path } && objectPathIdentity.Identity == path.Identity)
			{
				if (((ClientObject)base.ObjectData.CollectionData[num]).ParentCollection == this)
				{
					((ClientObject)base.ObjectData.CollectionData[num]).ParentCollection = null;
				}
				base.ObjectData.CollectionData.RemoveAt(num);
			}
		}
	}
}
/// <typeparam name="T"></typeparam>
public abstract class ClientObjectCollection<T> : ClientObjectCollection, IQueryable<T>, IEnumerable<T>, IQueryable, IEnumerable
{
	private ClientObjectPrototype<T> m_itemPrototype;

	public T this[int index]
	{
		get
		{
			ThrowIfCollectionNotInited();
			return (T)GetItemAtIndex(index);
		}
	}

	public Type ElementType => typeof(T);

	public Expression Expression => Expression.Constant(this);

	public IQueryProvider Provider => base.Context.QueryProvider;

	public ClientObjectCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ClientObjectPrototype<T> RetrieveItems()
	{
		if (m_itemPrototype == null)
		{
			m_itemPrototype = new ClientObjectPrototype<T>(base.Query, childItem: true);
		}
		return m_itemPrototype;
	}

	public IEnumerator<T> GetEnumerator()
	{
		ThrowIfCollectionNotInited();
		int originalCount = Count;
		for (int i = 0; i < Count; i++)
		{
			if (originalCount != Count)
			{
				throw new InvalidOperationException(Resources.GetString("CollectionModified"));
			}
			yield return (T)GetItemAtIndex(i);
		}
	}

	internal override object[] ReadChildItems(JsonReader reader)
	{
		if (reader == null)
		{
			throw new ArgumentNullException("reader");
		}
		return reader.ReadObjectArray(typeof(T));
	}

	internal override void CleanupQuery()
	{
		base.CleanupQuery();
		m_itemPrototype = null;
	}
}
