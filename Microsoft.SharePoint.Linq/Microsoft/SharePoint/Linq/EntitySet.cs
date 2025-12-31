using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using System.Linq.Expressions;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

/// <summary>Provides for deferred loading and relationship maintenance for the “many” side of one-to-many and many-to-many relationships</summary>
/// <typeparam name="TEntity">The type of the member of the collection.</typeparam>
[DataContract]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class EntitySet<TEntity> : IList<TEntity>, ICollection<TEntity>, IOrderedQueryable<TEntity>, IQueryable<TEntity>, IEnumerable<TEntity>, IOrderedQueryable, IQueryable, IList, ICollection, IEnumerable, IBaseEntitySet, ICloneable where TEntity : class
{
	[DataMember]
	internal bool Loaded { get; private set; }

	[DataMember]
	private List<TEntity> entities { get; set; }

	internal Func<IEnumerable<TEntity>> Func { get; set; }

	/// <summary>Gets the total number of items in the <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" />.</summary>
	/// <returns>A <see cref="T:System.Int32" /> that represents the number of items in the collection.</returns>
	public int Count => Load().Count;

	bool ICollection<TEntity>.IsReadOnly
	{
		get
		{
			ULS.SendTraceTag(6875205u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Not supported EntitySet<TEntity>.IsReadOnly");
			throw new NotImplementedException();
		}
	}

	/// <summary>Not implemented.</summary>
	/// <exception cref="T:System.NotImplementedException">This method is called.</exception>
	bool IList.IsReadOnly
	{
		get
		{
			ULS.SendTraceTag(6875206u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Not supported EntitySet<TEntity>.IsReadOnly");
			throw new NotImplementedException();
		}
	}

	/// <summary>Gets the type of the items in the <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" />.</summary>
	/// <returns>A <see cref="T:System.Type" /> object that represents the type of the items in the collection.</returns>
	Type IQueryable.ElementType => typeof(TEntity);

	/// <summary>Gets the expression tree of the most recent Language Integrated Query (LINQ) query of the <see cref="T:Microsoft.SharePoint.Linq.EntityList`1" />.</summary>
	/// <returns>An <see cref="T:System.Linq.Expressions.Expression" /> that represents the LINQ query.</returns>
	Expression IQueryable.Expression
	{
		get
		{
			Expression<Func<IQueryable<TEntity>>> expression = () => Load().AsQueryable();
			return expression.Body;
		}
	}

	/// <summary>Gets an object that translates expression tree queries into Collaborative Application Markup Language (CAML) queries and executes them.</summary>
	/// <returns>A <see cref="T:System.Linq.IQueryProvider" /> that provides the CAML translations of queries.</returns>
	IQueryProvider IQueryable.Provider => SPLinqProvider.Singleton;

	/// <summary>Gets or sets the item at the specified index.</summary>
	/// <param name="index">The index of the item.</param>
	public TEntity this[int index]
	{
		get
		{
			return Load()[index];
		}
		set
		{
			if (value == null || !Load().Contains(value))
			{
				RemoveAt(index);
				Insert(index, value);
			}
		}
	}

	/// <summary>Gets or sets the item at the specified index.</summary>
	/// <returns>A <see cref="T:System.Object" /> that represents the item at the specified index and that is castable to the type of entities represented by the <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" />.</returns>
	/// <param name="index">The index of the item.</param>
	object IList.this[int index]
	{
		get
		{
			return this[index];
		}
		set
		{
			this[index] = (TEntity)value;
		}
	}

	/// <summary>Not implemented.</summary>
	/// <exception cref="T:System.NotImplementedException">This method is called.</exception>
	bool IList.IsFixedSize
	{
		get
		{
			ULS.SendTraceTag(6875209u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Not supported EntitySety<TEntity>.IsFixedSize");
			throw new NotImplementedException();
		}
	}

	/// <summary>Not implemented.</summary>
	/// <exception cref="T:System.NotImplementedException">This method is called.</exception>
	bool ICollection.IsSynchronized
	{
		get
		{
			ULS.SendTraceTag(6875210u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Not supported EntitySet<TEntity>.IsSynchronized");
			throw new NotImplementedException();
		}
	}

	/// <summary>Not implemented.</summary>
	/// <exception cref="T:System.NotImplementedException">This method is called.</exception>
	object ICollection.SyncRoot
	{
		get
		{
			ULS.SendTraceTag(6875211u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Not supported EntitySet<TEntity>.SyncRoot");
			throw new NotImplementedException();
		}
	}

	bool IBaseEntitySet.Loaded => Loaded;

	/// <summary>Raised after a change to this <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" /> object.</summary>
	public event EventHandler OnChanged;

	/// <summary>Raised before a change to this <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" /> object.</summary>
	public event EventHandler OnChanging;

	/// <summary>Raised when the <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" /> object is synchronized with the entities that it represents.</summary>
	public event EventHandler<AssociationChangedEventArgs<TEntity>> OnSync;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" /> class</summary>
	public EntitySet()
	{
	}

	private List<TEntity> Load()
	{
		if (!Loaded)
		{
			if (Func == null)
			{
				entities = new List<TEntity>();
			}
			else
			{
				entities = new List<TEntity>(Func());
			}
			Loaded = true;
		}
		return entities;
	}

	/// <summary>Replaces the entities currently associated with this <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" /> with the specified collection.</summary>
	/// <param name="entities">The collection of entities with which the current set is replaced.</param>
	public void Assign(IEnumerable<TEntity> entities)
	{
		Assign(entities, fireEvents: true);
	}

	internal void Assign(IEnumerable<TEntity> entities, bool fireEvents)
	{
		bool flag = false;
		List<TEntity> list = ((entities == null) ? new List<TEntity>() : new List<TEntity>(entities));
		List<TEntity> list2 = null;
		List<TEntity> list3 = null;
		TEntity[] array = Load().ToArray();
		foreach (TEntity val in array)
		{
			if (list.Contains(val))
			{
				continue;
			}
			try
			{
				if (fireEvents && !flag && this.OnChanging != null)
				{
					flag = true;
					this.OnChanging(this, null);
				}
				Remove(val, fireEvents: false);
				if (list3 == null)
				{
					list3 = new List<TEntity>();
				}
				list3.Add(val);
			}
			catch (Exception ex)
			{
				Util.LogException(TaggingUtilities.ReserveTag(6875201u), ex);
				foreach (TEntity item in list3)
				{
					Add(item, fireEvents: false);
				}
				throw;
			}
		}
		foreach (TEntity item2 in list)
		{
			if (Load().Contains(item2))
			{
				continue;
			}
			try
			{
				if (fireEvents && !flag && this.OnChanging != null)
				{
					flag = true;
					this.OnChanging(this, null);
				}
				Add(item2, fireEvents: false);
				if (list2 == null)
				{
					list2 = new List<TEntity>();
				}
				list2.Add(item2);
			}
			catch (Exception ex2)
			{
				Util.LogException(TaggingUtilities.ReserveTag(6875202u), ex2);
				foreach (TEntity item3 in list2)
				{
					Remove(item3, fireEvents: false);
				}
				throw;
			}
		}
		if (fireEvents && flag && this.OnChanged != null)
		{
			this.OnChanged(this, null);
		}
	}

	/// <summary>Adds the specified entity to the <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" />.</summary>
	/// <param name="entity">The entity that is added.</param>
	public void Add(TEntity entity)
	{
		Add(entity, fireEvents: true);
	}

	/// <summary>Not implemented. Use <see cref="M:Microsoft.SharePoint.Linq.EntitySet`1.Add(`0)" />.</summary>
	/// <param name="value"></param>
	/// <exception cref="T:System.NotImplementedException">This method is called.</exception>
	int IList.Add(object value)
	{
		ULS.SendTraceTag(6875203u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Add is not supported");
		throw new NotImplementedException();
	}

	internal void Add(TEntity entity, bool fireEvents)
	{
		Insert(Load().Count(), entity, fireEvents);
	}

	/// <summary>Removes all entities from this <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" />.</summary>
	public void Clear()
	{
		bool flag = false;
		List<TEntity> list = null;
		TEntity[] array = Load().ToArray();
		foreach (TEntity val in array)
		{
			try
			{
				if (!flag && this.OnChanging != null)
				{
					flag = true;
					this.OnChanging(this, null);
				}
				Remove(val, fireEvents: false);
				if (list == null)
				{
					list = new List<TEntity>();
				}
				list.Add(val);
			}
			catch (Exception ex)
			{
				Util.LogException(TaggingUtilities.ReserveTag(6875204u), ex);
				foreach (TEntity item in list)
				{
					Add(item, fireEvents: false);
				}
				throw;
			}
		}
		if (flag && this.OnChanged != null)
		{
			this.OnChanged(this, null);
		}
	}

	/// <summary>Indicates whether a specified entity is in the <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" />. </summary>
	/// <returns>true, if the entity is present; false otherwise..</returns>
	/// <param name="entity">The entity whose presence is questioned.</param>
	public bool Contains(TEntity entity)
	{
		return Load().Contains(entity);
	}

	/// <summary>Indicates whether a specified object is in the <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" />. </summary>
	/// <returns>true, if the object is present; false otherwise..</returns>
	/// <param name="value">The object whose presence is questioned.</param>
	public bool Contains(object value)
	{
		return Contains((TEntity)value);
	}

	/// <summary>Copies the members of the <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" /> to the specified array beginning at the specified array index.</summary>
	/// <param name="array">The target array.</param>
	/// <param name="arrayIndex">The zero-based index in the array at which copying begins.</param>
	public void CopyTo(TEntity[] array, int arrayIndex)
	{
		Load().CopyTo(array, arrayIndex);
	}

	/// <summary>Copies the members of the <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" /> to the specified array beginning at the specified array index.</summary>
	/// <param name="array">The target array.</param>
	/// <param name="index">The zero-based index in the array at which copying begins.</param>
	public void CopyTo(Array array, int index)
	{
		Load().ToArray().CopyTo(array, index);
	}

	/// <summary>Removes the specified entity from the <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" />.</summary>
	/// <returns>true, if the entity is successfully removed; false if it is not successfully removed or if it is not in the collection.</returns>
	/// <param name="entity">The entity that is removed.</param>
	public bool Remove(TEntity entity)
	{
		return Remove(entity, fireEvents: true);
	}

	/// <summary>Removes the specified object from the <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" />.</summary>
	/// <param name="value">The object that is removed.</param>
	public void Remove(object value)
	{
		Remove((TEntity)value);
	}

	internal bool Remove(TEntity entity, bool fireEvents)
	{
		int num = IndexOf(entity);
		if (-1 == num)
		{
			return false;
		}
		RemoveAt(num, fireEvents);
		return true;
	}

	/// <summary>Returns an enumerator that iterates through the <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" />.</summary>
	/// <returns>A <see cref="T:System.Collections.Generic.IEnumerator`1" /> that can iterate through the collection.</returns>
	public IEnumerator<TEntity> GetEnumerator()
	{
		return Load().GetEnumerator();
	}

	/// <summary>Returns an object that iterates the <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" />.</summary>
	/// <returns>An <see cref="T:System.Collections.IEnumerator" /> that can iterate the collection.</returns>
	IEnumerator IEnumerable.GetEnumerator()
	{
		return Load().GetEnumerator();
	}

	/// <summary>Returns the zero-based index of the first occurrence of the specified entity in the collection.</summary>
	/// <returns>A <see cref="T:System.Int32" /> that represents the zero-based index of the specified entity in the <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" />.</returns>
	/// <param name="entity">The entity whose index is returned.</param>
	public int IndexOf(TEntity entity)
	{
		return Load().IndexOf(entity);
	}

	/// <summary>Returns the zero-based index of the first occurrence of the specified object in the collection.</summary>
	/// <returns>A <see cref="T:System.Int32" /> that represents the zero-based index of the specified entity in the <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" />.</returns>
	/// <param name="value">The object whose index is returned.</param>
	public int IndexOf(object value)
	{
		return IndexOf((TEntity)value);
	}

	/// <summary>Inserts a specified entity into the <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" /> at the specified index.</summary>
	/// <param name="index">The point in the collection where the new entity is inserted.</param>
	/// <param name="item">The entity that is inserted.</param>
	public void Insert(int index, TEntity item)
	{
		Insert(index, item, fireEvents: true);
	}

	/// <summary>Inserts the specified object into the <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" /> at the specified index.</summary>
	/// <param name="index">The point in the collection where the new object is inserted.</param>
	/// <param name="item">The object that is inserted.</param>
	void IList.Insert(int index, object item)
	{
		Insert(index, (TEntity)item, fireEvents: true);
	}

	internal void Insert(int index, TEntity entity, bool fireEvents)
	{
		if (entity != null && Load().Contains(entity))
		{
			return;
		}
		if (fireEvents && this.OnChanging != null)
		{
			this.OnChanging(this, null);
		}
		Load().Insert(index, entity);
		if (entity != null && this.OnSync != null)
		{
			try
			{
				this.OnSync(this, new AssociationChangedEventArgs<TEntity>(entity, AssociationChangedState.Added));
			}
			catch (Exception ex)
			{
				Util.LogException(TaggingUtilities.ReserveTag(6875207u), ex);
				Load().RemoveAt(index);
				throw;
			}
		}
		if (fireEvents && this.OnChanged != null)
		{
			this.OnChanged(this, null);
		}
	}

	/// <summary>Removes the entity at the specified zero-based index of the <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" />.</summary>
	/// <param name="index">The zero-based index of the entity that is removed.</param>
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
		TEntity val = Load()[index];
		Load().RemoveAt(index);
		if (val != null && this.OnSync != null)
		{
			try
			{
				this.OnSync(this, new AssociationChangedEventArgs<TEntity>(val, AssociationChangedState.Removed));
			}
			catch (Exception ex)
			{
				Util.LogException(TaggingUtilities.ReserveTag(6875208u), ex);
				Load().Insert(index, val);
				throw;
			}
		}
		if (fireEvents && this.OnChanged != null)
		{
			this.OnChanged(this, null);
		}
	}

	[OnSerializing]
	private void OnSerializing(StreamingContext context)
	{
		Load();
	}

	IEnumerable<object> IBaseEntitySet.GetUntypedEntities()
	{
		return Load().AsEnumerable<object>();
	}

	void IBaseEntitySet.SetUntypedEntities(IEnumerable<object> entities, bool fireEvents)
	{
		Assign(entities?.Cast<TEntity>(), fireEvents);
	}

	bool IBaseEntitySet.RemoveUntypedEntity(object entity, bool fireEvents)
	{
		return Remove((TEntity)entity, fireEvents);
	}

	void IBaseEntitySet.AddUntypedEntity(object entity, bool fireEvents)
	{
		Add((TEntity)entity, fireEvents);
	}

	/// <summary>Creates a shallow copy of the <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" />.</summary>
	/// <returns>A <see cref="T:System.Object" /> (castable <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" />) whose property values refer to the same objects as the property values of this <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" />.</returns>
	public object Clone()
	{
		EntitySet<TEntity> entitySet = new EntitySet<TEntity>();
		if (Loaded)
		{
			entitySet.entities = new List<TEntity>(entities);
		}
		entitySet.Loaded = Loaded;
		entitySet.Func = Func;
		return entitySet;
	}
}
