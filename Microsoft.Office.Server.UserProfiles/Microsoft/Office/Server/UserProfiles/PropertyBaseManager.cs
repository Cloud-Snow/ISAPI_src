using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Abstract base class for classes that add, remove, retrieve, and manage profile properties.</summary>
/// <typeparam name="T"></typeparam>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public abstract class PropertyBaseManager<T> : IEnumerable<T>, IEnumerable where T : PropertyBase
{
	private class PropertyBaseManagerEnumerator : IEnumerator<T>, IDisposable, IEnumerator
	{
		private IEnumerator m_GenericEnumerator;

		private bool m_IncludeSections;

		public T Current => (T)m_GenericEnumerator.Current;

		object IEnumerator.Current => m_GenericEnumerator.Current;

		public PropertyBaseManagerEnumerator(IEnumerator genericEnumerator, bool includeSections)
		{
			m_GenericEnumerator = genericEnumerator;
			m_IncludeSections = includeSections;
			m_GenericEnumerator.Reset();
		}

		public bool MoveNext()
		{
			bool flag;
			if (m_IncludeSections)
			{
				flag = m_GenericEnumerator.MoveNext();
			}
			else
			{
				T val;
				do
				{
					flag = m_GenericEnumerator.MoveNext();
					if (!flag)
					{
						break;
					}
					val = (T)m_GenericEnumerator.Current;
				}
				while (val.IsSection);
			}
			return flag;
		}

		public void Reset()
		{
			m_GenericEnumerator.Reset();
		}

		public void Dispose()
		{
			m_GenericEnumerator = null;
		}
	}

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	internal Guid m_partitionID;

	private bool m_ArePropertiesLoaded;

	private object lockObject = new object();

	private ArrayList m_Properties;

	internal Hashtable m_PropertiesByName;

	internal Hashtable m_PropertiesByURI;

	internal Hashtable m_PropertiesByID;

	internal Hashtable m_SectionsByName;

	internal Hashtable m_SectionsByID;

	/// <summary>Gets an ArrayList of properties in this collection, not including sections.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Collections.ArrayList" />
	/// .</returns>
	protected internal ArrayList Properties => m_Properties;

	/// <summary>Gets the number of properties and sections in this collection.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Int32" />
	/// .</returns>
	public int Count
	{
		get
		{
			if (!m_ArePropertiesLoaded)
			{
				LoadProperties();
			}
			return m_Properties.Count;
		}
	}

	/// <summary>Gets the number of properties in this collection, not counting sections.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Int32" />
	/// .</returns>
	public int CountProperties
	{
		get
		{
			if (!m_ArePropertiesLoaded)
			{
				LoadProperties();
			}
			return m_PropertiesByName.Values.Count;
		}
	}

	/// <summary>Gets the number of sections in this collection.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Int32" />
	/// .</returns>
	public int CountSections
	{
		get
		{
			if (!m_ArePropertiesLoaded)
			{
				LoadProperties();
			}
			return m_SectionsByName.Values.Count;
		}
	}

	/// <summary>Gets the default language for this service context.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Int32" />
	/// .</returns>
	public int DefaultLanguage => m_UserProfileApplicationProxy.InstalledDefaultLanguage;

	/// <summary>Gets an ArrayList of properties in this collection, including sections.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Collections.ArrayList" />
	/// .</returns>
	public ArrayList PropertiesWithSection
	{
		get
		{
			if (!m_ArePropertiesLoaded)
			{
				LoadProperties();
			}
			return (ArrayList)Properties.Clone();
		}
	}

	internal Guid PartitionID => m_partitionID;

	/// <summary>Returns a ConnectionManager object that represents the data source connection associated with this property.</summary>
	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.UserProfiles.ConnectionManager" />
	/// .</returns>
	protected ConnectionManager ConnectionManager => new ConnectionManager(m_UserProfileApplicationProxy, m_partitionID);

	private ProfilePropertyManager ProfilePropertyManager => ProfilePropertyManager.Get(m_UserProfileApplicationProxy, m_partitionID);

	internal PropertyBaseManager(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		Initialize(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext), partitionID);
	}

	internal PropertyBaseManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		Initialize(userProfileApplicationProxy, partitionID);
	}

	private void Initialize(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		m_UserProfileApplicationProxy = userProfileApplicationProxy;
		m_partitionID = partitionID;
		m_ArePropertiesLoaded = false;
		m_Properties = new ArrayList();
		m_PropertiesByName = new Hashtable(StringComparer.OrdinalIgnoreCase);
		m_PropertiesByURI = new Hashtable(StringComparer.OrdinalIgnoreCase);
		m_PropertiesByID = new Hashtable(StringComparer.OrdinalIgnoreCase);
		m_SectionsByName = new Hashtable(StringComparer.OrdinalIgnoreCase);
		m_SectionsByID = new Hashtable(StringComparer.OrdinalIgnoreCase);
	}

	/// <summary>Gets the property with the specified URI.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Collections.Generic.IEnumerator`1" />
	/// .</returns>
	/// <param name="propertyURI"></param>
	public T GetPropertyByURI(string propertyURI)
	{
		return GetProperty(propertyURI, null, null, null, null);
	}

	/// <summary>Gets a section property with the specified name.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Collections.Generic.IEnumerator`1" />
	/// .</returns>
	/// <param name="sectionName"></param>
	public T GetSectionByName(string sectionName)
	{
		return GetProperty(null, null, null, sectionName, null);
	}

	/// <summary>Gets the property with the specified name.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Collections.Generic.IEnumerator`1" />
	/// .</returns>
	/// <param name="propertyName"></param>
	public T GetPropertyByName(string propertyName)
	{
		return GetProperty(null, propertyName, null, null, null);
	}

	internal T GetPropertyById(long propertyID)
	{
		return GetProperty(null, null, propertyID, null, null);
	}

	internal T GetSectionById(long propertyID)
	{
		return GetProperty(null, null, null, null, propertyID);
	}

	/// <summary>Gets an IEnumerator object for enumerating property and section objects in this collection.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Collections.Generic.IEnumerator`1" />
	/// .</returns>
	public IEnumerator<T> GetEnumerator()
	{
		return GetConditionalEnumerator(includeSections: false);
	}

	internal IEnumerator<T> GetConditionalEnumerator(bool includeSections)
	{
		if (!m_ArePropertiesLoaded)
		{
			LoadProperties();
		}
		IEnumerator<T> enumerator = new PropertyBaseManagerEnumerator((m_Properties.Clone() as ArrayList).GetEnumerator(), includeSections);
		enumerator.Reset();
		return enumerator;
	}

	/// <summary>Gets an IEnumerator for enumerating through the profile and section properties in this collection.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Collections.IEnumerator" />
	/// .</returns>
	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetConditionalEnumerator(includeSections: false);
	}

	/// <summary>Adds a property to the database.</summary>
	/// <param name="property"></param>
	public void Add(T property)
	{
		AdminCheck(StringResourceManager.GetString("PropertyAddAccessPermissionError"));
		if (property == null)
		{
			throw new ArgumentNullException("property");
		}
		ArrayList arrayList = new ArrayList();
		property.ActionValidate(PropertyBase.DBAction.Insert);
		arrayList.Add(property);
		PropertyBase.Update(m_UserProfileApplicationProxy, m_partitionID, arrayList, null, null);
		arrayList.Clear();
		AddToCollections(property);
	}

	/// <summary>Removes the profile property with the specified URI.</summary>
	/// <param name="propertyURI"></param>
	public void RemovePropertyByURI(string propertyURI)
	{
		Remove(propertyURI, null, null);
	}

	/// <summary>Removes the profile property with the specified name.</summary>
	/// <param name="propertyName"></param>
	public void RemovePropertyByName(string propertyName)
	{
		Remove(null, propertyName, null);
	}

	/// <summary>Removes the section property with the specified name.</summary>
	/// <param name="sectionName"></param>
	public void RemoveSectionByName(string sectionName)
	{
		Remove(null, null, sectionName);
	}

	/// <summary>Removes the profile or section property with the specified name from the database.</summary>
	/// <param name="name"></param>
	/// <param name="isSection"></param>
	public void RemoveByName(string name, bool isSection)
	{
		if (isSection)
		{
			RemoveSectionByName(name);
		}
		else
		{
			RemovePropertyByName(name);
		}
	}

	/// <summary>Clears this instances property data.</summary>
	public virtual void Reset()
	{
		using (new SPLoggingLockTag(6420188u, lockObject))
		{
			m_ArePropertiesLoaded = false;
			m_Properties.Clear();
			m_PropertiesByName.Clear();
			m_PropertiesByURI.Clear();
			m_PropertiesByID.Clear();
			m_SectionsByName.Clear();
			m_SectionsByID.Clear();
		}
	}

	internal abstract SqlCommand LoadPropertyDataFromDB(out SqlSession sqlSession);

	/// <param name="record"></param>
	protected abstract T CreateManagedClass(IDataRecord record);

	/// <summary>Compares the display order of two profile type properties.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Int32" />
	/// .</returns>
	/// <param name="propertyA"></param>
	/// <param name="propertyB"></param>
	protected abstract int OrderCompare(T propertyA, T propertyB);

	/// <param name="cmd"></param>
	protected virtual void PostLoadPropertyDataFromDB(SqlCommand cmd)
	{
	}

	internal virtual SqlCommand LoadPropertyLocalizationDataFromDB(out SqlSession sqlSession)
	{
		sqlSession = null;
		return null;
	}

	/// <summary>Loads the profile properties from the database.</summary>
	protected virtual void LoadProperties()
	{
		using (new SPLoggingLockTag(6420189u, lockObject))
		{
			if (!m_ArePropertiesLoaded)
			{
				LoadPropertiesInternal();
			}
		}
	}

	private void LoadPropertiesInternal()
	{
		SqlSession sqlSession;
		using (SqlCommand sqlCommand = LoadPropertyDataFromDB(out sqlSession))
		{
			Reset();
			try
			{
				using (SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sqlCommand))
				{
					while (sqlDataReader.Read())
					{
						T val = CreateManagedClass(sqlDataReader);
						if (val != null)
						{
							if (val.IsSection)
							{
								m_SectionsByName[val.Name.Trim()] = val;
								m_SectionsByID[val.PropertyID] = val;
							}
							else
							{
								m_PropertiesByName[val.Name.Trim()] = val;
								m_PropertiesByURI[val.URI.Trim()] = val;
								m_PropertiesByID[val.PropertyID] = val;
							}
							m_Properties.Add(val);
						}
					}
				}
				PostLoadPropertyDataFromDB(sqlCommand);
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(830026082u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}::LoadProperties(): {1}.", GetType(), ex);
				throw new UserProfileException(StringResourceManager.GetString("Exception_Property_cs26"));
			}
		}
		using (SqlCommand sqlCommand2 = LoadPropertyLocalizationDataFromDB(out sqlSession))
		{
			if (sqlCommand2 != null)
			{
				try
				{
					using SqlDataReader sqlDataReader2 = sqlSession.ExecuteReader(sqlCommand2);
					while (sqlDataReader2.Read())
					{
						long num = (long)sqlDataReader2["PropertyId"];
						T val2 = (T)m_PropertiesByID[num];
						if (val2 == null)
						{
							val2 = (T)m_SectionsByID[num];
						}
						val2?.InitializeLocalizedText(sqlDataReader2);
					}
				}
				catch (SqlException ex2)
				{
					ULS.SendTraceTag(830026085u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "PropertyCollection::LoadProperties() Localized Text: {0}.", ex2);
					throw new UserProfileException(StringResourceManager.GetString("Exception_Property_cs16"));
				}
			}
		}
		m_ArePropertiesLoaded = true;
	}

	/// <summary>Removes the property with the specified URI and property or section name from the database.</summary>
	/// <param name="propertyURI"></param>
	/// <param name="propertyName"></param>
	/// <param name="sectionName"></param>
	protected abstract void Remove(string propertyURI, string propertyName, string sectionName);

	/// <summary>Removes the specified property from the database.</summary>
	/// <param name="property"></param>
	protected void Remove(T property)
	{
		AdminCheck(StringResourceManager.GetString("PropertyRemoveAccessPermissionError"));
		property.RemoveAllMappings();
		property.ActionValidate(PropertyBase.DBAction.Delete);
		ArrayList arrayList = new ArrayList();
		arrayList.Add(property);
		PropertyBase.Update(m_UserProfileApplicationProxy, m_partitionID, null, null, arrayList);
		arrayList.Clear();
		RemoveFromCollections(property);
	}

	internal void AddToCollections(T property)
	{
		if (property.IsSection)
		{
			m_SectionsByName[property.Name.Trim()] = property;
			m_SectionsByID[property.PropertyID] = property;
		}
		else
		{
			m_PropertiesByName[property.Name.Trim()] = property;
			m_PropertiesByURI[property.URI.Trim()] = property;
			m_PropertiesByID[property.PropertyID] = property;
		}
		int i;
		for (i = 0; i < m_Properties.Count && OrderCompare((T)m_Properties[i], property) < 0; i = checked(i + 1))
		{
		}
		m_Properties.Insert(i, property);
	}

	internal void RemoveFromCollections(T property)
	{
		if (property.IsSection)
		{
			m_SectionsByName.Remove(property.Name.Trim());
			m_SectionsByID.Remove(property.PropertyID);
		}
		else
		{
			m_PropertiesByName.Remove(property.Name.Trim());
			m_PropertiesByURI.Remove(property.URI.Trim());
			m_PropertiesByID.Remove(property.PropertyID);
		}
		m_Properties.Remove(property);
	}

	internal void AdminCheck(string message)
	{
		if (!ProfileManagerBase.CanManagePeople(m_UserProfileApplicationProxy))
		{
			throw new UnauthorizedAccessException(message);
		}
	}

	internal T GetProperty(string propertyURI, string propertyName, object propertyID, string sectionName, object sectionPropertyID)
	{
		if (!m_ArePropertiesLoaded)
		{
			LoadProperties();
		}
		if (propertyURI != null)
		{
			return (T)m_PropertiesByURI[propertyURI.Trim()];
		}
		if (propertyName != null)
		{
			return (T)m_PropertiesByName[propertyName.Trim()];
		}
		if (propertyID != null)
		{
			return (T)m_PropertiesByID[(long)propertyID];
		}
		if (sectionName != null)
		{
			return (T)m_SectionsByName[sectionName.Trim()];
		}
		if (sectionPropertyID != null)
		{
			return (T)m_SectionsByID[(long)sectionPropertyID];
		}
		throw new ArgumentException(StringResourceManager.GetString("Exception_Property_cs28"));
	}
}
