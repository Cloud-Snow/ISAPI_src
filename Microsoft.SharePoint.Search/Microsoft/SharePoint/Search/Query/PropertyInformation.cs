using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Query;

/// <summary>Provides information about a managed property.</summary>
[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PropertyInformation
{
	private string m_strName;

	private string m_strDescription;

	private Type m_type;

	[DataMember]
	private string m_TypeFullName;

	private bool m_bRetrievable;

	private bool m_bIndexed;

	private bool m_bSortable;

	private bool m_bRefinable;

	/// <summary>Gets the property name.</summary>
	/// <returns>A string containing the name.</returns>
	[DataMember]
	public string Name
	{
		get
		{
			return m_strName;
		}
		private set
		{
			m_strName = value;
		}
	}

	/// <summary>Gets the property description.</summary>
	/// <returns>A string containing the description.</returns>
	[DataMember]
	public string Description
	{
		get
		{
			return m_strDescription;
		}
		private set
		{
			m_strDescription = value;
		}
	}

	/// <summary>Gets the property data type.</summary>
	/// <returns>An object of type System.Type representing the managed property type.</returns>
	public Type Type
	{
		get
		{
			if (m_type != null)
			{
				return m_type;
			}
			if (!string.IsNullOrEmpty(m_TypeFullName))
			{
				m_type = Type.GetType(m_TypeFullName);
			}
			return m_type;
		}
		private set
		{
			m_type = value;
			if (m_type != null)
			{
				m_TypeFullName = m_type.FullName;
			}
		}
	}

	/// <summary>Gets a Boolean value indicating whether the property value can be retrieved.</summary>
	/// <returns>true if the property can be retrieved; otherwise, false.</returns>
	[DataMember]
	public bool Retrievable
	{
		get
		{
			return m_bRetrievable;
		}
		private set
		{
			m_bRetrievable = value;
		}
	}

	/// <summary>Gets a Boolean value indicating whether the property can be used in full-text SQL syntax queries.</summary>
	/// <returns>true if the property can be used in SQL syntax queries; otherwise, false.</returns>
	[DataMember]
	public bool FullTextQueriable
	{
		get
		{
			return m_bIndexed;
		}
		private set
		{
			m_bIndexed = value;
		}
	}

	[DataMember]
	public bool Sortable
	{
		get
		{
			return m_bSortable;
		}
		private set
		{
			m_bSortable = value;
		}
	}

	[DataMember]
	public bool Refinable
	{
		get
		{
			return m_bRefinable;
		}
		private set
		{
			m_bRefinable = value;
		}
	}

	internal PropertyInformation(string strName, string strDescription, Type type, bool bRetrievable, bool bIndexed)
	{
		Init(strName, strDescription, type, bRetrievable, bIndexed, bSortable: false, bRefinable: false);
	}

	internal PropertyInformation(string strName, string strDescription, Type type, bool bRetrievable, bool bIndexed, bool bSortable, bool bRefinable)
	{
		Init(strName, strDescription, type, bRetrievable, bIndexed, bSortable, bRefinable);
	}

	private void Init(string strName, string strDescription, Type type, bool bRetrievable, bool bIndexed, bool bSortable, bool bRefinable)
	{
		m_strName = strName;
		m_strDescription = strDescription;
		Type = type;
		m_bRetrievable = bRetrievable;
		m_bIndexed = bIndexed;
		m_bSortable = bSortable;
		m_bRefinable = bRefinable;
	}
}
