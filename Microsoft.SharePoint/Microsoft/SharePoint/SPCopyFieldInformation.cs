using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents type information that is associated with fields being copied across servers.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPCopyFieldInformation
{
	private string m_name;

	private string m_internalName;

	private Guid m_id;

	private object m_value;

	private SPFieldType m_type;

	private bool m_readOnly;

	/// <summary>Gets or sets the display name for the copied field.</summary>
	/// <returns>A string that represents the name.</returns>
	public string DisplayName
	{
		get
		{
			return m_name;
		}
		set
		{
			m_name = value;
		}
	}

	/// <summary>Gets or sets the internal name that is used for the copied field.</summary>
	/// <returns>A string that represents the name.</returns>
	public string InternalName
	{
		get
		{
			return m_internalName;
		}
		set
		{
			m_internalName = value;
		}
	}

	/// <summary>Gets or sets the GUID of the copied field.</summary>
	/// <returns>A System.Guid object that contains the GUID.</returns>
	public Guid Id
	{
		get
		{
			return m_id;
		}
		set
		{
			m_id = value;
		}
	}

	/// <summary>Gets or sets the value of the copied field.</summary>
	/// <returns>A System.Object object that represents the value.</returns>
	public object Value
	{
		get
		{
			return m_value;
		}
		set
		{
			m_value = value;
		}
	}

	/// <summary>Gets or sets the type of the copied field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPFieldType" /> value that specifies the type of field.</returns>
	public SPFieldType Type
	{
		get
		{
			return m_type;
		}
		set
		{
			m_type = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether values in the copied field can be modified.</summary>
	/// <returns>true if the field can be modified; otherwise, false. </returns>
	public bool ReadOnlyField
	{
		get
		{
			return m_readOnly;
		}
		set
		{
			m_readOnly = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPCopyFieldInformation" /> class.</summary>
	public SPCopyFieldInformation()
	{
	}
}
