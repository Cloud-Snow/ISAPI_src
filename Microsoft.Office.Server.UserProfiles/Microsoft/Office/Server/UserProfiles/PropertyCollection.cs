using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a collection of Property objects. </summary>
[Obsolete("PropertyCollection is replaced by ProfileSubtypePropertyManager.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PropertyCollection : IEnumerable
{
	private class PropertyCollectionEnumerator : IEnumerator
	{
		private IEnumerator m_profileSubtypeEnumerator;

		public object Current => new Property((ProfileSubtypeProperty)m_profileSubtypeEnumerator.Current);

		public PropertyCollectionEnumerator(IEnumerator profileSubtypeEnumerator)
		{
			m_profileSubtypeEnumerator = profileSubtypeEnumerator;
			profileSubtypeEnumerator.Reset();
		}

		public bool MoveNext()
		{
			return m_profileSubtypeEnumerator.MoveNext();
		}

		public void Reset()
		{
			m_profileSubtypeEnumerator.Reset();
		}
	}

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private Guid m_partitionID;

	private bool m_IncludeSections;

	private ProfileSubtypePropertyManager m_PropertyManager;

	private string m_profileName;

	public string SubtypeName => m_profileName;

	/// <summary>Gets the number of user profile property objects for this collection.</summary>
	/// <returns>The number of user profile property objects for this collection.</returns>
	public int Count => m_PropertyManager.Count;

	public int DefaultLanguage => m_PropertyManager.DefaultLanguage;

	/// <summary>Gets a value indicating whether access to the <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyCollection" /> is synchronized (thread safe).</summary>
	/// <returns>true if the property collection is synchronized; otherwise, false.</returns>
	public bool IsSynchronized => false;

	/// <returns>An object that can be used to synchronize access to this property collection.</returns>
	public object SyncRoot => m_PropertyManager.Properties.SyncRoot;

	internal int ReplicableSchemaVersion => m_PropertyManager.ReplicableSchemaVersion;

	[Obsolete("PropertyCollection needs to be constructed with subtypeName.")]
	internal PropertyCollection(SPServiceContext serviceContext)
		: this(serviceContext, fIncludeSection: false)
	{
	}

	[Obsolete("PropertyCollection needs to be constructed with subtypeName.")]
	internal PropertyCollection(SPServiceContext serviceContext, bool fIncludeSection)
		: this(serviceContext, "UserProfile", fIncludeSection)
	{
	}

	internal PropertyCollection(SPServiceContext serviceContext, string subtypeName)
		: this(serviceContext, subtypeName, fIncludeSection: false)
	{
	}

	internal PropertyCollection(SPServiceContext serviceContext, string subtypeName, bool fIncludeSection)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		Initialize(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext), partitionID, subtypeName, fIncludeSection);
	}

	[Obsolete("PropertyCollection needs to be constructed with subtypeName.")]
	internal PropertyCollection(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
		: this(userProfileApplicationProxy, partitionID, fIncludeSection: false)
	{
	}

	[Obsolete("PropertyCollection needs to be constructed with subtypeName.")]
	internal PropertyCollection(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, bool fIncludeSection)
		: this(userProfileApplicationProxy, partitionID, "UserProfile", fIncludeSection)
	{
	}

	internal PropertyCollection(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, string subtypeName)
		: this(userProfileApplicationProxy, partitionID, subtypeName, fIncludeSection: false)
	{
	}

	internal PropertyCollection(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, string subtypeName, bool fIncludeSection)
	{
		Initialize(userProfileApplicationProxy, partitionID, subtypeName, fIncludeSection);
	}

	private void Initialize(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, string subtypeName, bool fIncludeSection)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		m_UserProfileApplicationProxy = userProfileApplicationProxy;
		m_partitionID = partitionID;
		m_profileName = subtypeName;
		m_IncludeSections = fIncludeSection;
		m_PropertyManager = ProfilePropertyManager.Get(m_UserProfileApplicationProxy, m_partitionID).GetProfileSubtypeProperties(m_profileName);
	}

	/// <summary>Gets a property by URI.</summary>
	/// <returns> The that contains the <see cref="T:Microsoft.Office.Server.UserProfiles.Property" /> object.</returns>
	/// <param name="strPropURI">The URI of the property.</param>
	public Property GetPropertyByURI(string strPropURI)
	{
		ProfileSubtypeProperty propertyByURI = m_PropertyManager.GetPropertyByURI(strPropURI);
		if (propertyByURI != null)
		{
			return new Property(propertyByURI);
		}
		return null;
	}

	/// <summary>Gets a section by name.</summary>
	/// <returns>The  that contains the <see cref="T:Microsoft.Office.Server.UserProfiles.Property" /> object.</returns>
	/// <param name="strSectionName">The name of the section.</param>
	public Property GetSectionByName(string strSectionName)
	{
		ProfileSubtypeProperty sectionByName = m_PropertyManager.GetSectionByName(strSectionName);
		if (sectionByName != null)
		{
			return new Property(sectionByName);
		}
		return null;
	}

	/// <summary>Gets a property by name.</summary>
	/// <returns> The that contains the <see cref="T:Microsoft.Office.Server.UserProfiles.Property" /> object.</returns>
	/// <param name="strPropName">The name of the property.</param>
	public Property GetPropertyByName(string strPropName)
	{
		ProfileSubtypeProperty propertyByName = m_PropertyManager.GetPropertyByName(strPropName);
		if (propertyByName != null)
		{
			return new Property(propertyByName);
		}
		return null;
	}

	internal Property GetPropertyById(long propertyId)
	{
		ProfileSubtypeProperty propertyById = m_PropertyManager.GetPropertyById(propertyId);
		if (propertyById != null)
		{
			return new Property(propertyById);
		}
		return null;
	}

	/// <summary>Copies the elements of the property collection to an array, starting at a specified index.</summary>
	/// <param name="array">A one-dimensional array to which the property elements are copied.</param>
	/// <param name="index">The zero-based index in the array at which copying begins.</param>
	public void CopyTo(Array array, int index)
	{
		if (array == null)
		{
			throw new ArgumentNullException("array");
		}
		IEnumerator enumerator = GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				Property value = (Property)enumerator.Current;
				array.SetValue(value, checked(index++));
			}
		}
		finally
		{
			IDisposable disposable = enumerator as IDisposable;
			if (disposable != null)
			{
				disposable.Dispose();
			}
		}
	}

	/// <summary>Gets the enumerator for the properties.</summary>
	/// <returns>The   that represents the enumerator for the properties.</returns>
	public IEnumerator GetEnumerator()
	{
		return new PropertyCollectionEnumerator(m_PropertyManager.GetConditionalEnumerator(m_IncludeSections));
	}

	/// <summary>Creates a <see cref="T:Microsoft.Office.Server.UserProfiles.Property" /> object and specifies whether the property is a section.</summary>
	/// <returns>The   object that represents the new property object.</returns>
	/// <param name="fIsSection">true if this property is a section; otherwise, false.</param>
	public Property Create(bool fIsSection)
	{
		m_PropertyManager.AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
		if (fIsSection)
		{
			TestSectionRelatedAction();
		}
		CoreProperty coreProperty = m_PropertyManager.CorePropertyManager.Create(fIsSection);
		ProfileTypeProperty typeProperty = m_PropertyManager.TypePropertyManager.Create(coreProperty);
		ProfileSubtypeProperty subtypeProperty = m_PropertyManager.Create(typeProperty);
		return new Property(subtypeProperty);
	}

	/// <summary>Adds a property to this site.</summary>
	/// <param name="property">The <see cref="T:Microsoft.Office.Server.UserProfiles.Property" /> object to be added to this site.</param>
	public void Add(Property property)
	{
		if (property == null)
		{
			throw new ArgumentNullException("property");
		}
		if (property.m_SubtypeProperty == null)
		{
			throw new ArgumentNullException("property.m_SubtypeProperty");
		}
		if (property.IsSection)
		{
			TestSectionRelatedAction();
		}
		m_PropertyManager.AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
		m_PropertyManager.CorePropertyManager.Add(property.m_SubtypeProperty.CoreProperty);
		m_PropertyManager.TypePropertyManager.Add(property.m_SubtypeProperty.TypeProperty);
		m_PropertyManager.Add(property.m_SubtypeProperty);
	}

	/// <summary>Removes the property from the user profile database by the URI of the property.</summary>
	/// <param name="strPropURI">The URI of the property to be removed from the user profile database.</param>
	public void RemovePropertyByURI(string strPropURI)
	{
		m_PropertyManager.RemovePropertyByURI(strPropURI);
	}

	/// <summary>Removes the property from the user profile database by the name of the property.</summary>
	/// <param name="strPropName">The name of the property to be removed from the user profile database.</param>
	public void RemovePropertyByName(string strPropName)
	{
		m_PropertyManager.RemovePropertyByName(strPropName);
	}

	/// <summary>Removes the specified section by name.</summary>
	/// <param name="strSectionName">The name of the section.</param>
	public void RemoveSectionByName(string strSectionName)
	{
		TestSectionRelatedAction();
		m_PropertyManager.RemoveSectionByName(strSectionName);
	}

	/// <summary>Removes a property or section object from the user profile database by name.</summary>
	/// <param name="strName">The name of the property or section object to be removed from the user profile database.</param>
	/// <param name="fIsSection">true if this property is a section; otherwise, false.</param>
	public void RemoveByName(string strName, bool fIsSection)
	{
		m_PropertyManager.RemoveByName(strName, fIsSection);
	}

	/// <summary>Sets the specified display order of the properties by property URI.</summary>
	/// <param name="strPropURI">The URI of the property.</param>
	/// <param name="nDisplayOrder">The order of the display.</param>
	public void SetDisplayOrderByPropertyURI(string strPropURI, int nDisplayOrder)
	{
		m_PropertyManager.SetDisplayOrderByPropertyURI(strPropURI, nDisplayOrder);
	}

	/// <summary>Sets the specified display order of the properties by property name.</summary>
	/// <param name="strPropName">The name of the property.</param>
	/// <param name="nDisplayOrder">The order of the display.</param>
	public void SetDisplayOrderByPropertyName(string strPropName, int nDisplayOrder)
	{
		m_PropertyManager.SetDisplayOrderByPropertyName(strPropName, nDisplayOrder);
	}

	/// <summary>Sets the specified display order of the properties by section name.</summary>
	/// <param name="strSectionName">The section name of the property.</param>
	/// <param name="nDisplayOrder">The order of the display of the properties.</param>
	public void SetDisplayOrderBySectionName(string strSectionName, int nDisplayOrder)
	{
		m_PropertyManager.SetDisplayOrderBySectionName(strSectionName, nDisplayOrder);
	}

	/// <summary>Sets the specified display order of the properties by name.</summary>
	/// <param name="strName">The name of the property.</param>
	/// <param name="fIsSection">true if this property is a section; otherwise, false.</param>
	/// <param name="nDisplayOrder">The order of the display.</param>
	public void SetDisplayOrderByName(string strName, bool fIsSection, int nDisplayOrder)
	{
		m_PropertyManager.SetDisplayOrderByName(strName, fIsSection, nDisplayOrder);
	}

	/// <summary>Commits the changes made to the display order to the user profile database.</summary>
	public void CommitDisplayOrder()
	{
		m_PropertyManager.CommitDisplayOrder();
	}

	private void TestSectionRelatedAction()
	{
		if (!m_IncludeSections)
		{
			throw new InvalidOperationException(StringResourceManager.GetString("Exception_Property_cs25"));
		}
	}
}
