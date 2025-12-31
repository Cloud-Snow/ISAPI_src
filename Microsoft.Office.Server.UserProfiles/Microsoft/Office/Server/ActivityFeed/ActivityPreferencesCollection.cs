using System;
using System.Collections;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityPreference" /> objects.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ActivityPreferencesCollection : IEnumerable<ActivityPreference>, IEnumerable
{
	internal ActivityManager m_objManager;

	private List<ActivityPreference> m_ActivityPreferences;

	private Dictionary<long, ActivityPreference> m_IdMap;

	/// <summary>Gets a count of items in the collection.</summary>
	public int Count
	{
		get
		{
			if (m_ActivityPreferences == null)
			{
				return 0;
			}
			return m_ActivityPreferences.Count;
		}
	}

	/// <summary>Gets an ActivityPreference object for the <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> with the specified identifier.</summary>
	/// <param name="activityTypeId">The identifier of the ActivityType stored in the ActivityPreference to be returned.</param>
	public ActivityPreference this[long activityTypeId]
	{
		get
		{
			if (m_IdMap.ContainsKey(activityTypeId))
			{
				return m_IdMap[activityTypeId];
			}
			return null;
		}
	}

	internal void Initialize(ActivityManager objManager)
	{
		if (objManager == null)
		{
			throw new ArgumentNullException("objManager");
		}
		m_objManager = objManager;
		m_ActivityPreferences = new List<ActivityPreference>();
		m_IdMap = new Dictionary<long, ActivityPreference>();
	}

	internal void Populate()
	{
		using SqlDataReader sqlDataReader = Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.CallGet(Microsoft.Office.Server.ActivityFeed.ActivityPreferenceSchema.Mapping, new int[2] { 0, 1 }, new object[2] { m_objManager.PartitionID, m_objManager.CurrentUserId }, "activityFeed_GetActivityPreferences", m_objManager);
		if (sqlDataReader != null && sqlDataReader.HasRows)
		{
			while (sqlDataReader.Read())
			{
				ActivityPreference activityPreference = new ActivityPreference(m_objManager, sqlDataReader);
				Add(activityPreference);
			}
		}
	}

	internal ActivityPreferencesCollection(ActivityManager objManager)
	{
		Initialize(objManager);
		Populate();
	}

	/// <summary>Removes all elements from the collection.</summary>
	public void Clear()
	{
		for (int i = 0; i < m_ActivityPreferences.Count; i = checked(i + 1))
		{
			m_ActivityPreferences[i].Dispose();
		}
		m_ActivityPreferences.Clear();
		m_IdMap.Clear();
	}

	/// <summary>Clears and repopulates the collection from the social database.</summary>
	public void Refresh()
	{
		Clear();
		Populate();
	}

	/// <summary>Creates a new ActivityPreference object for the <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> object with the specified identifier and returns it.</summary>
	/// <param name="activityTypeId">The identifier of the ActivityType for which the preference is to be created.</param>
	public ActivityPreference Create(long activityTypeId)
	{
		if (m_IdMap.ContainsKey(activityTypeId))
		{
			return null;
		}
		ActivityPreference activityPreference = new ActivityPreference(m_objManager, activityTypeId);
		Add(activityPreference);
		return activityPreference;
	}

	internal void Add(ActivityPreference activityPreference)
	{
		if (!m_ActivityPreferences.Contains(activityPreference))
		{
			m_ActivityPreferences.Add(activityPreference);
			m_IdMap.Add(activityPreference.ActivityTypeId, activityPreference);
		}
	}

	/// <summary>Removes the specified ActivityPreference object from the collection.</summary>
	/// <param name="activityPreference"></param>
	public void Remove(ActivityPreference activityPreference)
	{
		if (m_ActivityPreferences == null)
		{
			throw new InvalidDeleteOperationException("Object is either not bound to or has changed within the database.");
		}
		int num = m_ActivityPreferences.IndexOf(activityPreference);
		if (num < 0 || num >= m_ActivityPreferences.Count)
		{
			throw new ArgumentOutOfRangeException();
		}
		RemoveAt(num);
	}

	internal void RemoveAt(int i)
	{
		if (m_ActivityPreferences == null)
		{
			throw new InvalidDeleteOperationException("Object is either not bound to or has changed within the database.");
		}
		if (i < 0 || i >= m_ActivityPreferences.Count)
		{
			throw new ArgumentOutOfRangeException();
		}
		ActivityPreference activityPreference = m_ActivityPreferences[i];
		activityPreference.Remove();
		m_ActivityPreferences.RemoveAt(i);
		m_IdMap.Remove(activityPreference.ActivityTypeId);
	}

	/// <summary>Commits data in the collection to the social database.</summary>
	public void Commit()
	{
		if (m_ActivityPreferences != null)
		{
			for (int i = 0; i < m_ActivityPreferences.Count; i = checked(i + 1))
			{
				m_ActivityPreferences[i].Commit();
			}
		}
	}

	/// <summary>Gets the current user’s preferences for each <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> object managed by the <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityManager" /> object.</summary>
	/// <returns>A list of <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityPreferencePerType" /> objects.
	///
	/// </returns>
	public List<ActivityPreferencePerType> GetActivityPreferencesPerType()
	{
		List<ActivityPreferencePerType> list = new List<ActivityPreferencePerType>();
		IEnumerator<ActivityType> enumerator = m_objManager.ActivityTypes.GetEnumerator();
		while (enumerator != null && enumerator.MoveNext())
		{
			if (!enumerator.Current.ActivityTypeName.StartsWith("INTERNAL_", StringComparison.OrdinalIgnoreCase))
			{
				ActivityPreferencePerType activityPreferencePerType = new ActivityPreferencePerType();
				activityPreferencePerType.ActivityType = enumerator.Current;
				if (m_ActivityPreferences.Count <= 0)
				{
					activityPreferencePerType.IsSet = true;
				}
				else
				{
					activityPreferencePerType.IsSet = !m_IdMap.ContainsKey(enumerator.Current.ActivityTypeId);
				}
				list.Add(activityPreferencePerType);
			}
		}
		return list;
	}

	/// <summary>Sets the current user's preferences for each <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> object managed by the <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityManager" />.</summary>
	/// <param name="alist"></param>
	public void SetActivityPreferencesPerType(List<ActivityPreferencePerType> alist)
	{
		if (alist == null)
		{
			throw new ArgumentNullException("alist");
		}
		bool flag = false;
		for (int i = 0; i < alist.Count; i = checked(i + 1))
		{
			ActivityType activityType = m_objManager.ActivityTypes[alist[i].ActivityType.ActivityTypeId];
			if (activityType == null || activityType.ActivityTypeName.StartsWith("INTERNAL_", StringComparison.OrdinalIgnoreCase))
			{
				continue;
			}
			ActivityPreference activityPreference = null;
			if (!alist[i].IsSet)
			{
				activityPreference = Create(activityType.ActivityTypeId);
			}
			else
			{
				activityPreference = this[activityType.ActivityTypeId];
				if (activityPreference != null)
				{
					Remove(activityPreference);
				}
			}
			if (activityPreference != null)
			{
				flag = true;
			}
		}
		if (flag)
		{
			Commit();
		}
	}

	/// <summary>Gets an enumerator for iterating through the collection.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator<ActivityPreference> GetEnumerator()
	{
		if (m_ActivityPreferences == null)
		{
			throw new InvalidGetOperationException("Object is either not bound to or has changed within the database.");
		}
		return m_ActivityPreferences.GetEnumerator();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	IEnumerator IEnumerable.GetEnumerator()
	{
		if (m_ActivityPreferences == null)
		{
			throw new InvalidGetOperationException("Object is either not bound to or has changed within the database.");
		}
		return ((IEnumerable)m_ActivityPreferences).GetEnumerator();
	}
}
