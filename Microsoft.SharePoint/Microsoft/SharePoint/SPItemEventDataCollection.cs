using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Holds the properties of an item in state, which can be the current properties of the item (for Before events), properties that the item will have (for updating events), or changed properties of the item (for After events).</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPItemEventDataCollection : IEnumerable
{
	[NonSerialized]
	private object m_propertiesParam;

	private bool m_marshalOnDemand;

	private bool m_allowChanges;

	private Hashtable m_properties;

	private Hashtable m_changedProperties;

	/// <summary>Gets the event data with the specified key from the collection.</summary>
	/// <returns>An object that represents the event data.</returns>
	/// <param name="key">A string that contains the key.</param>
	public object this[string key]
	{
		get
		{
			return Properties[key];
		}
		set
		{
			if (m_allowChanges)
			{
				Properties[key] = value;
				ChangedProperties[key] = value;
				return;
			}
			string message = SPResource.GetString(CultureInfo.CurrentUICulture, "EventPropertiesCannotBeChanged");
			throw new InvalidOperationException(message);
		}
	}

	internal Hashtable Properties
	{
		get
		{
			if (m_properties == null && m_marshalOnDemand)
			{
				SetProperties();
			}
			return m_properties;
		}
	}

	/// <summary>Gets properties that have changed in the collection.</summary>
	/// <returns>A System.Collections.Hashtable object that represents the changes.</returns>
	public Hashtable ChangedProperties
	{
		get
		{
			if (m_changedProperties == null)
			{
				m_changedProperties = new Hashtable();
			}
			return m_changedProperties;
		}
	}

	[SubsetCallableIncludeInternalMember]
	internal bool PropertiesChanged
	{
		get
		{
			if (m_changedProperties != null && m_changedProperties.Count > 0)
			{
				return true;
			}
			return false;
		}
	}

	internal SPItemEventDataCollection(object properties, bool marshalOnDemand, bool allowChanges)
	{
		m_marshalOnDemand = marshalOnDemand;
		m_propertiesParam = properties;
		m_allowChanges = allowChanges;
		if (!marshalOnDemand)
		{
			SetProperties();
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator GetEnumerator()
	{
		return Properties.GetEnumerator();
	}

	internal object[,] GetChangedProperties()
	{
		return SPUtility.ArrayFromHashtable(m_changedProperties);
	}

	private void SetProperties()
	{
		m_properties = SPUtility.HashtableFromArray(m_propertiesParam);
	}
}
