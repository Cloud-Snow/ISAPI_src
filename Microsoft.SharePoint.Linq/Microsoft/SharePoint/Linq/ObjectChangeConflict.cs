using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

/// <summary>Specifies information about discrepancies between the current client value of one or more fields in a list item and the current database values of the fields. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ObjectChangeConflict
{
	internal EntityRef EntityRef { get; private set; }

	internal SPListItem RefreshedListItem { get; private set; }

	/// <summary>Gets the list item (as an <see cref="T:System.Object" />) for which there is one or more discrepancies.</summary>
	/// <returns>The <see cref="T:System.Object" /> for which there is one or more discrepancies. </returns>
	public object Object => EntityRef.Entity;

	/// <summary>Gets a value that indicates whether the list item had been deleted from the database before the <see cref="M:Microsoft.SharePoint.Linq.DataContext.SubmitChanges(Microsoft.SharePoint.Linq.ConflictMode)" /> method was called.</summary>
	/// <returns>true if the list item had been deleted; otherwise false. </returns>
	public bool IsDeleted { get; internal set; }

	/// <summary>Gets a value indicating whether the discrepancies have been resolved.</summary>
	/// <returns>true if the discrepancies are resolved; otherwise false.</returns>
	public bool IsResolved { get; private set; }

	/// <summary>Gets a collection of objects that represent the discrepancies between the current values of the list item’s fields and the values they have in the database.</summary>
	/// <returns>A <see cref="T:System.Collections.ObjectModel.ReadOnlyCollection`1" /> of <see cref="T:Microsoft.SharePoint.Linq.MemberChangeConflict" /> objects that represent the discrepancies.</returns>
	public ReadOnlyCollection<MemberChangeConflict> MemberConflicts { get; private set; }

	internal ObjectChangeConflict(EntityRef entityRef)
	{
		EntityRef = entityRef;
	}

	/// <summary>Resolves the discrepancies by assigning each field and property, for which there is a discrepancy, a value that is persisted to the database on the next call of <see cref="M:Microsoft.SharePoint.Linq.DataContext.SubmitChanges" />.</summary>
	public void Resolve()
	{
		Resolve(RefreshMode.KeepChanges);
	}

	/// <summary>Resolves the discrepancies by assigning each field and property, for which there is a discrepancy, a value that is persisted to the database on the next call of <see cref="M:Microsoft.SharePoint.Linq.DataContext.SubmitChanges" />.</summary>
	/// <param name="refreshMode">A value that specifies how to resolve the conflict.</param>
	public void Resolve(RefreshMode refreshMode)
	{
		Resolve(refreshMode, autoResolveDeletes: true);
	}

	/// <summary>Resolves the discrepancies by assigning each field and property, for which there is a discrepancy, a value that is persisted to the database on the next call of <see cref="M:Microsoft.SharePoint.Linq.DataContext.SubmitChanges" />.</summary>
	/// <param name="refreshMode">A value that specifies how to resolve the conflict.</param>
	/// <param name="autoResolveDeletes">true to treat the conflict as resolved if the list item being changed has been deleted from the database; false to throw InvalidOperationException if the list item being changed has been deleted from the database</param>
	/// <exception cref="T:System.InvalidOperationException">
	///   <paramref name="autoResolveDeletes" /> is false and the list item being updated has been deleted from the database.</exception>
	public void Resolve(RefreshMode refreshMode, bool autoResolveDeletes)
	{
		if (IsResolved)
		{
			return;
		}
		if (IsDeleted)
		{
			if (!autoResolveDeletes)
			{
				ULS.SendTraceTag(6875331u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Cannot refresh deleted enity");
				throw new InvalidOperationException(Resources.GetString("CannotRefreshDeletedEntity"));
			}
			EntityRef.Item = RefreshedListItem;
			IsResolved = true;
			return;
		}
		if (MemberConflicts == null)
		{
			if (EntityRef.Entity is ICustomMapping customMapping)
			{
				customMapping.Resolve(refreshMode, EntityRef.Item, RefreshedListItem);
			}
			EntityRef.Item = RefreshedListItem;
			EntityRef.RefreshEntityWithListItem();
			IsResolved = true;
			return;
		}
		foreach (MemberChangeConflict memberConflict in MemberConflicts)
		{
			memberConflict.Resolve(refreshMode);
		}
	}

	internal void Update(RefreshMode refreshMode)
	{
		if (!IsResolved && MemberConflicts.All((MemberChangeConflict mcc) => mcc.IsResolved))
		{
			if (EntityRef.Entity is ICustomMapping customMapping)
			{
				customMapping.Resolve(refreshMode, EntityRef.Item, RefreshedListItem);
			}
			EntityRef.Item = RefreshedListItem;
			EntityRef.RefreshEntityWithListItem();
			IsResolved = true;
		}
	}

	internal void InitializeMemberChangeConflicts(SPListItem refreshedListItem)
	{
		RefreshedListItem = refreshedListItem;
		IList<MemberChangeConflict> list = null;
		IDictionary<string, object> originalValues = ((ITrackOriginalValues)EntityRef.Entity).OriginalValues;
		foreach (PropertyMap item in EntityRef.ItemMappingInfo.Properties.Where((PropertyMap pm) => AssociationType.Backward != pm.AssociationType && !pm.ReadOnly))
		{
			object fromEntity = item.GetFromEntity(EntityRef.Entity);
			object fromListItem = item.GetFromListItem(EntityRef.DataContext, RefreshedListItem, null, null);
			if (Util.AreValuesDifferent(fromEntity, fromListItem))
			{
				if (list == null)
				{
					list = new List<MemberChangeConflict>();
				}
				object value = null;
				bool isModified = originalValues?.TryGetValue(item.MemberName, out value) ?? false;
				list.Add(new MemberChangeConflict(item, this, fromEntity, value, fromListItem, isModified));
			}
		}
		if (list != null)
		{
			MemberConflicts = new ReadOnlyCollection<MemberChangeConflict>(list);
		}
	}
}
