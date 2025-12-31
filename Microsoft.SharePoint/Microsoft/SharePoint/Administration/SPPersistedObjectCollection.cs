using System;
using System.Collections;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Provides a base class for collections that manage <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObject" /> objects.</summary>
/// <typeparam name="T"></typeparam>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPPersistedObjectCollection<T> : IEnumerable<T>, IEnumerable where T : SPPersistedObject
{
	private class Enumerator<C> : IEnumerator<C>, IDisposable, IEnumerator where C : SPPersistedObject
	{
		private IEnumerator<C> m_Enumerator;

		private SPPersistedObjectCollection<C> m_Collection;

		C IEnumerator<C>.Current => m_Enumerator.Current;

		public object Current => m_Enumerator.Current;

		public Enumerator(SPPersistedObjectCollection<C> collection)
		{
			m_Collection = collection;
			Reset();
		}

		public void Dispose()
		{
			m_Enumerator.Dispose();
		}

		public bool MoveNext()
		{
			return m_Enumerator.MoveNext();
		}

		public void Reset()
		{
			m_Enumerator = m_Collection.GetEnumeratorImpl();
		}
	}

	private SPPersistedObject m_Parent;

	private ISPPersistedStoreProvider m_persistedStoreProvider;

	private Comparison<T> m_comparison;

	/// <summary>Gets the parent object that declares this collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObject" /> object that represents the parent object.</returns>
	protected internal SPPersistedObject Parent => m_Parent;

	internal Comparison<T> Comparison => m_comparison;

	private SPConfigurationDatabase ConfigurationDatabase => m_persistedStoreProvider.ConfigurationDatabase;

	private ICollection<Guid> BackingList => m_persistedStoreProvider.GetBackingList(this);

	/// <summary>Gets the number of objects in the collection. </summary>
	/// <returns>A 32-bit integer that indicates the number of objects in the collection.</returns>
	public int Count => BackingList.Count;

	/// <summary>Gets the persisted object in the collection based on the specified GUID.</summary>
	/// <returns>A type that represents the persisted object.</returns>
	/// <param name="objId">A System.Guid object that identifies the persisted object.</param>
	public T this[Guid objId] => (T)m_persistedStoreProvider.GetObject(objId);

	/// <summary>Gets the persisted object in the collection based on the specified name.</summary>
	/// <returns>A type that represents the persisted object.</returns>
	/// <param name="name">A string that contains the name of the object.</param>
	public virtual T this[string name] => GetValue<T>(name);

	/// <summary>Gets a Boolean value that indicates whether the collection contains any objects.</summary>
	/// <returns>true if the collection is empty; otherwise, false.</returns>
	public bool IsEmpty => BackingList.Count == 0;

	internal virtual SPPersistedObjectCollectionType CollectionType => SPPersistedObjectCollectionType.Children;

	/// <summary>Retrieves an object from the collection with the specified name and type.</summary>
	/// <returns>The object, if it exists; otherwise, null. </returns>
	/// <param name="name">The name of an object in the collection.           </param>
	/// <typeparam name="U"></typeparam>
	public U GetValue<U>(string name) where U : SPPersistedObject
	{
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		return (U)m_persistedStoreProvider.GetObject(name, Parent.Id, typeof(U));
	}

	/// <summary>Retrieves an object from the collection with the specified type and the default name. </summary>
	/// <returns>The object, if it exists; otherwise, null. </returns>
	/// <typeparam name="U"></typeparam>
	public U GetValue<U>() where U : SPPersistedObject
	{
		return GetValue<U>(SPConstants.DefaultLocalObjectName);
	}

	/// <summary>Retrieves an object from the collection with the specified ID and type.</summary>
	/// <returns>The object, if it exists; otherwise, null. </returns>
	/// <param name="id">A System.Guid object that identifies the object in the collection. </param>
	/// <typeparam name="U"></typeparam>
	public U GetValue<U>(Guid id) where U : SPPersistedObject
	{
		if (id == Guid.Empty)
		{
			throw new ArgumentNullException("id");
		}
		return (U)m_persistedStoreProvider.GetObject(id);
	}

	internal SPPersistedObject GetValue(Type type, string name)
	{
		if (null == type)
		{
			throw new ArgumentNullException("type");
		}
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		return m_persistedStoreProvider.GetObject(name, Parent.Id, type);
	}

	/// <summary>Gets an enumerator that can be used to iterate through the collection. </summary>
	/// <returns>A System.Collections.Generic.IEnumerator interface that can be used to iterate through the collection.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator<T> GetEnumerator()
	{
		return new Enumerator<T>(this);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	IEnumerator IEnumerable.GetEnumerator()
	{
		return new Enumerator<T>(this);
	}

	private IEnumerator<T> GetEnumeratorImpl()
	{
		foreach (Guid id in BackingList)
		{
			T obj = this[id];
			if (!(obj == null))
			{
				yield return obj;
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObjectCollection`1" /> class based on the specified object. </summary>
	/// <param name="parent">An object that represents the parent object that declares the collection.</param>
	protected SPPersistedObjectCollection(SPPersistedObject parent)
	{
		if (parent == null)
		{
			throw new ArgumentNullException("parent");
		}
		Initialize(parent);
	}

	protected SPPersistedObjectCollection(SPPersistedObject parent, Comparison<T> comparison)
		: this(parent)
	{
		m_comparison = comparison;
	}

	internal void Initialize(SPPersistedObject parent)
	{
		m_Parent = parent;
		m_persistedStoreProvider = parent.PersistedStoreProvider;
	}

	internal abstract SqlDataReader InitializeFromDatabase();
}
