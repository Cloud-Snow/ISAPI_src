using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Audience;

/// <summary>Represents a collection of portal sites that are associated with a specific audience. </summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AudienceSiteCollection : ICollection, IEnumerable
{
	/// <summary>Enumerates sites in the <see cref="T:Microsoft.Office.Server.Audience.AudienceSiteCollection" /> class.</summary>
	[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public class AudienceSiteEnumerator : IEnumerator
	{
		private AudienceSiteCollection m_AudienSites;

		private int m_SiteCount;

		private int m_Index;

		/// <summary>Returns the current object in the enumeration.</summary>
		/// <returns>Object that represents the current instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceSite" /> class in the enumeration.</returns>
		public object Current => m_AudienSites[m_Index];

		internal AudienceSiteEnumerator(AudienceSiteCollection AudienceSites)
		{
			m_AudienSites = AudienceSites;
			m_SiteCount = m_AudienSites.Count;
			m_Index = -1;
		}

		/// <summary>Advances the enumerator to the next element of the collection.</summary>
		/// <returns>true if the enumerator was is successfully advanced to the next element; false if the enumerator is passed the end of the collection.</returns>
		public bool MoveNext()
		{
			checked
			{
				m_Index++;
				if (m_Index >= m_SiteCount)
				{
					return false;
				}
				return true;
			}
		}

		/// <summary>Sets the enumerator to its initial position, which is before the first element in this collection.</summary>
		public void Reset()
		{
			m_Index = -1;
		}
	}

	private AudienceManager m_AudienceManager;

	private bool m_SitesLoad;

	private ArrayList m_AudienceSitesNameList;

	/// <summary>Gets the number of audience sites in the collection.</summary>
	/// <returns>A 32-bit signed integer that represents the number of audience sites in the collection.</returns>
	public int Count
	{
		get
		{
			if (!m_SitesLoad)
			{
				_LoadSites();
			}
			if (m_AudienceSitesNameList == null)
			{
				return 0;
			}
			return m_AudienceSitesNameList.Count;
		}
	}

	/// <summary>Gets a value indicating whether access to the <see cref="T:Microsoft.Office.Server.Audience.AudienceSiteCollection" /> object is synchronized (thread safe).</summary>
	/// <returns>A System.Boolean value; true if the collection is synchronized (thread safe); otherwise, false.</returns>
	public bool IsSynchronized => false;

	/// <summary>Returns the object that can be used to synchronize access to this collection.</summary>
	/// <returns>System.Object. Object that can be used to synchronize access to the collection.</returns>
	public object SyncRoot => m_AudienceSitesNameList.SyncRoot;

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.Audience.AudienceSite" /> object with the specified index from the collection.</summary>
	/// <returns>An instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceSite" /> class with the specified index.</returns>
	/// <param name="index">System.Int32.  Zero-based index of the item to get.
	/// </param>
	public AudienceSite this[int index]
	{
		get
		{
			if (!m_SitesLoad)
			{
				_LoadSites();
			}
			if (index < m_AudienceSitesNameList.Count)
			{
				return new AudienceSite(m_AudienceManager, (AudienceSiteInfo)m_AudienceSitesNameList[index]);
			}
			throw new AudienceArgumentException(StringResourceManager.GetString("Exception_AudienceSites_cs4"));
		}
	}

	/// <summary>Gets an array list of <see cref="T:Microsoft.Office.Server.Audience.AudienceSite" /> objects with the specified name from the collection.</summary>
	/// <returns>System.Collections.ArrayList. Object that contains a list of AudienceSite objects with the specified URL from the collection.</returns>
	/// <param name="SiteURL">A string that contains the URL of the target site.</param>
	public ArrayList this[string SiteURL]
	{
		get
		{
			if (!m_SitesLoad)
			{
				_LoadSites();
			}
			ArrayList arrayList = new ArrayList();
			if (Count > 0)
			{
				arrayList.Add(new AudienceSite(m_AudienceManager, (AudienceSiteInfo)m_AudienceSitesNameList[0]));
			}
			return arrayList;
		}
	}

	internal AudienceSiteCollection(AudienceManager Manager)
	{
		m_AudienceManager = Manager;
		m_SitesLoad = false;
	}

	private void _LoadSites()
	{
		m_AudienceSitesNameList = new ArrayList();
		m_AudienceSitesNameList.Add(new AudienceSiteInfo(m_AudienceManager.UserProfileApplicationProxy, AudienceAccessRights.AUDIENCE_READWRITECREATE));
		m_SitesLoad = true;
	}

	/// <summary>Copies the elements of the <see cref="T:Microsoft.Office.Server.Audience.AudienceSiteCollection" /> object to an array, starting at a specified index.</summary>
	/// <param name="array">A one-dimensional array of type System.Array to which the property elements are copied.</param>
	/// <param name="index">The zero-based index in the array at which copying begins.
	/// </param>
	public void CopyTo(Array array, int index)
	{
		checked
		{
			if (array == null || array.Rank != 1 || Count + index > array.Length)
			{
				throw new ArgumentException(StringResourceManager.GetString("AudiencesInvalidArrayError"), "array");
			}
			for (int i = 0; i < Count; i++)
			{
				array.SetValue(this[i], index + i);
			}
		}
	}

	/// <summary>Returns an enumerator that can iterate through the <see cref="T:Microsoft.Office.Server.Audience.AudienceSiteCollection" /> object.</summary>
	/// <returns>System.Collections.IEnumerator. Object that represents an enumerator that can be used to iterate through the collection.</returns>
	public IEnumerator GetEnumerator()
	{
		if (!m_SitesLoad)
		{
			_LoadSites();
		}
		return new AudienceSiteEnumerator(this);
	}
}
