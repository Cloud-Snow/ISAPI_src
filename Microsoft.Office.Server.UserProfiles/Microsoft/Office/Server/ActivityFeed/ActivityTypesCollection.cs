using System;
using System.Collections;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> objects.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ActivityTypesCollection : IEnumerable<ActivityType>, IEnumerable
{
	internal ActivityManager m_objManager;

	internal ActivityApplication m_Application;

	private List<ActivityType> m_ActivityTypes;

	private Dictionary<long, ActivityType> m_IdMap;

	private Dictionary<string, ActivityType> m_NameMap;

	/// <summary>Gets a count of items in the collection.</summary>
	public int Count
	{
		get
		{
			if (m_ActivityTypes == null)
			{
				return 0;
			}
			return m_ActivityTypes.Count;
		}
	}

	/// <summary>Returns the ActivityType object from the collection with the specified identifier.</summary>
	/// <param name="activityTypeId">The identifier of the ActivityType object to be returned.</param>
	public ActivityType this[long activityTypeId]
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

	/// <summary>Returns the ActivityType object from the collection with the specified name.</summary>
	/// <param name="activityTypeName">The name of the ActivityType to be returned.</param>
	public ActivityType this[string activityTypeName]
	{
		get
		{
			if (m_NameMap.ContainsKey(activityTypeName))
			{
				return m_NameMap[activityTypeName];
			}
			return null;
		}
	}

	internal void Initialize(ActivityManager objManager, ActivityApplication application)
	{
		if (objManager == null)
		{
			throw new ArgumentNullException("objManager");
		}
		if (application != null)
		{
			objManager.ThrowIfNotAdmin();
		}
		m_objManager = objManager;
		m_Application = application;
		m_ActivityTypes = new List<ActivityType>();
		m_IdMap = new Dictionary<long, ActivityType>();
		m_NameMap = new Dictionary<string, ActivityType>(StringComparer.OrdinalIgnoreCase);
	}

	internal void Populate()
	{
		SqlDataReader sqlDataReader;
		if (m_Application != null)
		{
			sqlDataReader = Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.CallGet(Microsoft.Office.Server.ActivityFeed.ActivityTypeSchema.Mapping, new int[2] { 0, 2 }, new object[2] { m_objManager.PartitionID, m_Application.ApplicationId }, "activityFeed_GetActivityTypes", m_objManager);
		}
		else
		{
			Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping[] mapping = Microsoft.Office.Server.ActivityFeed.ActivityTypeSchema.Mapping;
			int[] colPos = new int[1];
			sqlDataReader = Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.CallGet(mapping, colPos, new object[1] { m_objManager.PartitionID }, "activityFeed_GetActivityTypes", m_objManager);
		}
		using SqlDataReader sqlDataReader2 = sqlDataReader;
		if (sqlDataReader2 != null && sqlDataReader2.HasRows)
		{
			while (sqlDataReader2.Read())
			{
				ActivityType activityType = new ActivityType(m_objManager, m_Application, sqlDataReader2);
				Add(activityType);
			}
		}
	}

	internal ActivityTypesCollection(ActivityManager objManager, ActivityApplication application)
	{
		Initialize(objManager, application);
		Populate();
	}

	/// <summary>Removes all elements from the collection.</summary>
	public void Clear()
	{
		for (int i = 0; i < m_ActivityTypes.Count; i = checked(i + 1))
		{
			m_ActivityTypes[i].Dispose();
		}
		m_ActivityTypes.Clear();
		m_IdMap.Clear();
		m_NameMap.Clear();
	}

	/// <summary>Clears and repopulates the collection from the social database.</summary>
	public void Refresh()
	{
		Clear();
		Populate();
	}

	/// <summary>Creates an ActivityType object with the specified name, adds it to the collection, and returns it.</summary>
	/// <param name="activityTypeName">The name of the ActivityType object to be created.</param>
	public ActivityType Create(string activityTypeName)
	{
		m_objManager.ThrowIfNotAllowSchemaChanges();
		ActivityType activityType = new ActivityType(m_objManager, m_Application);
		activityType.ActivityTypeName = activityTypeName;
		Add(activityType);
		return activityType;
	}

	internal void Add(ActivityType activityType)
	{
		if (!m_ActivityTypes.Contains(activityType))
		{
			m_ActivityTypes.Add(activityType);
			if (activityType.ActivityTypeId != -1)
			{
				m_IdMap.Add(activityType.ActivityTypeId, activityType);
			}
			m_NameMap.Add(activityType.ActivityTypeName, activityType);
		}
	}

	/// <summary>Removes the specified ActivityType object from the collection.</summary>
	/// <param name="activityType">The ActivityType object to be removed.</param>
	public void Remove(ActivityType activityType)
	{
		m_objManager.ThrowIfNotAllowSchemaChanges();
		throw new NotImplementedException();
	}

	internal void RemoveAt(int i)
	{
		throw new NotImplementedException();
	}

	/// <summary>Saves all changes to the collection to the social database.</summary>
	public void Commit()
	{
		m_objManager.ThrowIfNotAllowSchemaChanges();
		if (m_ActivityTypes != null)
		{
			for (int i = 0; i < m_ActivityTypes.Count; i = checked(i + 1))
			{
				m_ActivityTypes[i].Commit();
			}
		}
	}

	/// <summary>Gets an enumerator for iterating through the collection.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator<ActivityType> GetEnumerator()
	{
		if (m_ActivityTypes == null)
		{
			throw new InvalidGetOperationException("Object is either not bound to or has changed within the database.");
		}
		return m_ActivityTypes.GetEnumerator();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	IEnumerator IEnumerable.GetEnumerator()
	{
		if (m_ActivityTypes == null)
		{
			throw new InvalidGetOperationException("Object is either not bound to or has changed within the database.");
		}
		return ((IEnumerable)m_ActivityTypes).GetEnumerator();
	}
}
