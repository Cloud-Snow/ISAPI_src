using System;
using System.Collections.Generic;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

/// <summary>Specifies information about a discrepancy between the value of a field (or list item metadata property) in the database and its value in the current process, its client value. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class MemberChangeConflict
{
	private PropertyMap pm;

	private ObjectChangeConflict occ;

	/// <summary>Gets the value of the field in the current process, the client value.</summary>
	/// <returns>A <see cref="T:System.Object" /> that represents the value of the field after the most recent change, if any, made in the current process.</returns>
	public object CurrentValue { get; private set; }

	/// <summary>Gets the value of the field in the content database.</summary>
	/// <returns>A <see cref="T:System.Object" /> that represents the value of the field in the database.</returns>
	public object DatabaseValue { get; private set; }

	/// <summary>Gets the value of the field as it was when it was last retrieved from the database by the current process.</summary>
	/// <returns>A <see cref="T:System.Object" /> that represents the value the field had in the database that last time it was retrieved by this current process. </returns>
	public object OriginalValue { get; private set; }

	/// <summary>Gets a value that indicates whether the current user has changed field value since it was last retrieved from the database.</summary>
	/// <returns>true, if the value has been changed by the current process; otherwise, false.</returns>
	public bool IsModified { get; private set; }

	/// <summary>Gets a value indicating whether the discrepancy has been resolved.</summary>
	/// <returns>true, if the discrepancy is resolved; otherwise, false.</returns>
	public bool IsResolved { get; private set; }

	/// <summary>Gets metadata information about the property of the list item object that represents the field for which there is a discrepancy.</summary>
	/// <returns>A <see cref="T:System.Reflection.MemberInfo" /> object that holds information about the property.</returns>
	public MemberInfo Member => pm.Member;

	internal MemberChangeConflict(PropertyMap pm, ObjectChangeConflict occ, object curVal, object origVal, object dbVal, bool isModified)
	{
		this.pm = pm;
		this.occ = occ;
		CurrentValue = curVal;
		OriginalValue = origVal;
		DatabaseValue = dbVal;
		IsModified = isModified;
	}

	/// <summary>Resolves the discrepancy by setting client value of the field (or property) to the specified object.</summary>
	/// <param name="value">The value to which the field (or property) should be set.</param>
	public void Resolve(object value)
	{
		Resolve(value, RefreshMode.KeepCurrentValues, isUserSpecifiedValue: true);
	}

	/// <summary>Resolves the discrepancy using the specified refresh mode.</summary>
	/// <param name="refreshMode">A value that specifies how to resolve the conflict.</param>
	public void Resolve(RefreshMode refreshMode)
	{
		Resolve(CurrentValue, refreshMode, isUserSpecifiedValue: false);
	}

	private void Resolve(object userValue, RefreshMode refreshMode, bool isUserSpecifiedValue)
	{
		if (IsResolved)
		{
			return;
		}
		bool flag = RefreshMode.OverwriteCurrentValues == refreshMode || (refreshMode == RefreshMode.KeepChanges && !IsModified);
		object obj = (flag ? DatabaseValue : userValue);
		if (PropertyMapType.Association == pm.PropertyMapType)
		{
			if (AssociationType.Single == pm.AssociationType)
			{
				if (isUserSpecifiedValue)
				{
					((IBaseEntityRef)CurrentValue).SetUntypedEntity(obj, fireEvents: false);
				}
				else
				{
					((IBaseEntityRef)CurrentValue).SetUntypedEntity(((IBaseEntityRef)obj).GetUntypedEntity(), fireEvents: false);
				}
			}
			else
			{
				if (AssociationType.Multi != pm.AssociationType)
				{
					ULS.SendTraceTag(6875298u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Invalid association type '{0}'", pm.AssociationType);
					throw new NotImplementedException(Resources.GetString("InvalidAssociationType", pm.AssociationType));
				}
				if (isUserSpecifiedValue)
				{
					((IBaseEntitySet)CurrentValue).SetUntypedEntities((IEnumerable<object>)obj, fireEvents: false);
				}
				else
				{
					((IBaseEntitySet)CurrentValue).SetUntypedEntities(((IBaseEntitySet)obj).GetUntypedEntities(), fireEvents: false);
				}
			}
		}
		else if (PropertyMapType.LookupList == pm.PropertyMapType)
		{
			if (isUserSpecifiedValue)
			{
				((IBaseLookupList)CurrentValue).SetUntypedItems((IEnumerable<object>)obj, fireEvents: false);
			}
			else
			{
				((IBaseLookupList)CurrentValue).SetUntypedItems(((IBaseLookupList)obj).GetUntypedItems(), fireEvents: false);
			}
		}
		else
		{
			if (PropertyMapType.DataServiceChoice == pm.PropertyMapType)
			{
				ULS.SendTraceTag(6875299u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Not supported propertyMapType '{0}', property internalName '{1}'", pm.PropertyMapType, pm.InternalName);
				throw new InvalidOperationException();
			}
			if (PropertyMapType.DataFile == pm.PropertyMapType)
			{
				ULS.SendTraceTag(6875328u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Not supported propertyMapType '{0}', property internalName '{1}'", pm.PropertyMapType, pm.InternalName);
				throw new InvalidOperationException();
			}
			if (PropertyMapType.Attachments == pm.PropertyMapType)
			{
				ULS.SendTraceTag(6875329u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Not supported propertyMapType '{0}', property internalName '{1}'", pm.PropertyMapType, pm.InternalName);
				throw new InvalidOperationException();
			}
			pm.SetToEntity(occ.EntityRef.Entity, obj);
		}
		if (IsModified && flag)
		{
			occ.EntityRef.DataContext.EntityTracker.RemovePropertyChange(occ.EntityRef, pm.MemberName);
		}
		else if (!IsModified && !flag)
		{
			occ.EntityRef.DataContext.EntityTracker.AddPropertyChange(occ.EntityRef, pm.MemberName, CurrentValue);
		}
		IsResolved = true;
		occ.Update(refreshMode);
	}
}
