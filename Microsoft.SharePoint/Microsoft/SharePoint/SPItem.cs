using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Abstract base class that constitutes the data transport item upon which forms operate.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public abstract class SPItem : SPSecurableObject
{
	/// <summary>Specifies an invalid item.</summary>
	public const int InvalidItemId = 0;

	internal const int NewItemId = -1;

	/// <summary>Stores the field objects associated with the item.</summary>
	protected SPFieldCollection m_Fields;

	private Dictionary<string, object> m_itemData;

	/// <summary>Gets or sets the collection of fields for metadata associated with the item.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the fields.</returns>
	public virtual SPFieldCollection Fields
	{
		get
		{
			return m_Fields;
		}
		set
		{
			m_Fields = value;
		}
	}

	/// <summary>Gets or sets the ID of the item.</summary>
	/// <returns>A 32-bit integer that specifies the ID.</returns>
	public virtual int ID
	{
		get
		{
			return 0;
		}
		set
		{
		}
	}

	/// <summary>Gets or sets a field object for the item that has the specified integer index.</summary>
	/// <returns>An object that represents the field.</returns>
	/// <param name="index">A 32-bit integer representing the index.</param>
	public abstract object this[int index] { get; set; }

	/// <summary>Gets or sets a field object for the item based on the specified internal name of the field.</summary>
	/// <returns>An object that represents the field.</returns>
	/// <param name="fieldName">A string containing the internal name of the field.</param>
	public abstract object this[string fieldName] { get; set; }

	public virtual Dictionary<string, object> ClientFormItemData
	{
		get
		{
			if (m_itemData == null)
			{
				m_itemData = new Dictionary<string, object>();
			}
			return m_itemData;
		}
	}

	internal override SPSecurableObjectImpl SecurableObjectImpl
	{
		get
		{
			throw new NotImplementedException();
		}
	}

	public override SPBasePermissions EffectiveBasePermissions
	{
		get
		{
			throw new NotImplementedException();
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override SPReusableAcl ReusableAcl
	{
		get
		{
			throw new NotImplementedException();
		}
	}

	public override SPSecurableObject FirstUniqueAncestorSecurableObject
	{
		get
		{
			throw new NotImplementedException();
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPItem" /> class.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedConstructor)]
	protected SPItem()
	{
	}

	/// <summary>Contains custom code for saving the state of the item in the respective store.</summary>
	public abstract void Update();

	/// <summary>Deletes the item from its store.</summary>
	public abstract void Delete();

	internal override SPReusableAcl GetReusableAcl(bool requirePermissionCheck, bool useCache)
	{
		throw new NotImplementedException();
	}

	public override SPBasePermissions GetUserEffectivePermissions(string userName)
	{
		throw new NotImplementedException();
	}

	internal override SPBasePermissions GetUserEffectivePermissionsOptimized(SPUser user)
	{
		throw new NotImplementedException();
	}

	public override SPPermissionInfo GetUserEffectivePermissionInfo(string userName)
	{
		throw new NotImplementedException();
	}
}
