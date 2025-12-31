using System;
using System.Linq;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Linq.Provider;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

internal class EntityRef
{
	public object Entity { get; private set; }

	public int Hash { get; private set; }

	public SPListItem Item { get; set; }

	public SPItemMappingInfo ItemMappingInfo { get; private set; }

	public DataContext DataContext { get; private set; }

	public SPDataList List { get; private set; }

	public EntityRef(object entity, SPDataList list, SPListItem item, SPItemMappingInfo itemMappingInfo, DataContext dc)
	{
		Item = item;
		List = list;
		Entity = entity;
		Hash = entity.GetHashCode();
		ItemMappingInfo = itemMappingInfo;
		DataContext = dc;
	}

	public void RefreshEntityWithListItem()
	{
		foreach (PropertyMap item in ItemMappingInfo.Properties.Where((PropertyMap p) => AssociationType.Backward != p.AssociationType && p.ReadOnly))
		{
			item.SetToEntity(Entity, item.GetFromListItem(DataContext, Item, Entity, null));
		}
		if (Entity is ICustomMapping customMapping)
		{
			customMapping.MapFrom(Item);
		}
	}

	public void RefreshListItemWithEntity(ITrackOriginalValues origVals)
	{
		foreach (PropertyMap item in from p in ItemMappingInfo.Properties
			where AssociationType.Backward != p.AssociationType && !p.ReadOnly && origVals.OriginalValues.ContainsKey(p.MemberName)
			orderby PropertyMapType.Association == p.PropertyMapType || PropertyMapType.DataServiceChoice == p.PropertyMapType
			select p)
		{
			item.SetToListItem(DataContext, Item, item.GetFromEntity(Entity));
		}
		if (Entity is ICustomMapping customMapping)
		{
			customMapping.MapTo(Item);
		}
	}

	public DataFile RefreshListFileWithEntity(ITrackOriginalValues origVals)
	{
		DataFile result = null;
		foreach (PropertyMap item in from p in ItemMappingInfo.Properties
			where AssociationType.Backward != p.AssociationType && !p.ReadOnly && origVals.OriginalValues.ContainsKey(p.MemberName)
			orderby PropertyMapType.Association == p.PropertyMapType || PropertyMapType.DataServiceChoice == p.PropertyMapType
			select p)
		{
			object fromEntity = item.GetFromEntity(Entity);
			item.SetToListItem(DataContext, Item, fromEntity);
			if (PropertyMapType.DataFile == item.PropertyMapType)
			{
				result = (DataFile)fromEntity;
			}
		}
		if (Entity is ICustomMapping customMapping)
		{
			customMapping.MapTo(Item);
		}
		return result;
	}

	public void UpdateAssociationFuncs()
	{
		foreach (PropertyMap item in ItemMappingInfo.Properties.Where((PropertyMap p) => PropertyMapType.Association == p.PropertyMapType))
		{
			item.GetFromListItem(DataContext, Item, Entity, null);
		}
	}
}
/// <summary>Provides for deferred loading and relationship maintenance for the singleton side of a one-to-many relationship.</summary>
/// <typeparam name="TEntity">The type of the entity on the singleton side of the relationship.</typeparam>
[DataContract]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class EntityRef<TEntity> : IBaseEntityRef, ICloneable where TEntity : class
{
	[DataMember]
	internal bool Loaded { get; private set; }

	[DataMember]
	private TEntity entity { get; set; }

	internal Func<TEntity> Func { get; set; }

	bool IBaseEntityRef.Loaded => Loaded;

	/// <summary>Raised after a change to this <see cref="T:Microsoft.SharePoint.Linq.EntityRef`1" /> object.</summary>
	public event EventHandler OnChanged;

	/// <summary>Raised before a change to this <see cref="T:Microsoft.SharePoint.Linq.EntityRef`1" /> object.</summary>
	public event EventHandler OnChanging;

	/// <summary>Raised when the <see cref="T:Microsoft.SharePoint.Linq.EntityRef`1" /> object is synchronized with the entity it represents.</summary>
	public event EventHandler<AssociationChangedEventArgs<TEntity>> OnSync;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Linq.EntityRef`1" /> class.</summary>
	public EntityRef()
	{
	}

	/// <summary>Returns the entity that is wrapped by this <see cref="T:Microsoft.SharePoint.Linq.EntityRef`1" /> object.</summary>
	/// <returns>A <see cref="T:System.Object" /> that represents the entity that is stored in a private field of this <see cref="T:Microsoft.SharePoint.Linq.EntityRef`1" /> object.</returns>
	public TEntity GetEntity()
	{
		if (!Loaded)
		{
			if (Func != null)
			{
				entity = Func();
			}
			else
			{
				entity = null;
			}
			Loaded = true;
		}
		return entity;
	}

	/// <summary>Sets the entity to which this <see cref="T:Microsoft.SharePoint.Linq.EntityRef`1" /> refers.</summary>
	/// <param name="entity">The entity to which the <see cref="T:Microsoft.SharePoint.Linq.EntityRef`1" /> is being pointed.</param>
	public void SetEntity(TEntity entity)
	{
		SetEntity(entity, fireEvents: true);
	}

	internal void SetEntity(TEntity entity, bool fireEvents)
	{
		TEntity val = GetEntity();
		if (object.ReferenceEquals(val, entity))
		{
			return;
		}
		if (fireEvents && this.OnChanging != null)
		{
			this.OnChanging(this, null);
		}
		if (val != null)
		{
			try
			{
				this.entity = null;
				if (this.OnSync != null)
				{
					this.OnSync(this, new AssociationChangedEventArgs<TEntity>(val, AssociationChangedState.Removed));
				}
			}
			catch (Exception ex)
			{
				Util.LogException(TaggingUtilities.ReserveTag(6875171u), ex);
				this.entity = val;
				throw;
			}
		}
		if (entity != null)
		{
			try
			{
				this.entity = entity;
				if (this.OnSync != null)
				{
					this.OnSync(this, new AssociationChangedEventArgs<TEntity>(entity, AssociationChangedState.Added));
				}
			}
			catch (Exception ex2)
			{
				Util.LogException(TaggingUtilities.ReserveTag(6875200u), ex2);
				this.entity = val;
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
		GetEntity();
	}

	object IBaseEntityRef.GetUntypedEntity()
	{
		return GetEntity();
	}

	void IBaseEntityRef.SetUntypedEntity(object entity, bool fireEvents)
	{
		SetEntity((TEntity)entity, fireEvents);
	}

	/// <summary>Creates a shallow copy of the <see cref="T:Microsoft.SharePoint.Linq.EntityRef`1" />.</summary>
	/// <returns>A <see cref="T:System.Object" /> (castable <see cref="T:Microsoft.SharePoint.Linq.EntityRef`1" />) whose property values refer to the same objects as the property values of this <see cref="T:Microsoft.SharePoint.Linq.EntityRef`1" />.</returns>
	public object Clone()
	{
		EntityRef<TEntity> entityRef = new EntityRef<TEntity>();
		entityRef.entity = entity;
		entityRef.Loaded = Loaded;
		entityRef.Func = Func;
		return entityRef;
	}
}
