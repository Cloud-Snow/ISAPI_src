using System;
using System.Collections;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityApplication" /> objects. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ActivityApplicationsCollection : IEnumerable<ActivityApplication>, IEnumerable
{
	internal ActivityManager m_objManager;

	private List<ActivityApplication> m_ActivityApplications;

	private Dictionary<long, ActivityApplication> m_IdMap;

	private Dictionary<string, ActivityApplication> m_NameMap;

	/// <summary>Gets a count of <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityApplication" /> objects in the collection.</summary>
	public int Count
	{
		get
		{
			if (m_ActivityApplications == null)
			{
				return 0;
			}
			return m_ActivityApplications.Count;
		}
	}

	/// <summary>Returns the <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityApplication" /> for the specified application identifier.</summary>
	/// <param name="applicationId">The application identifier of the ActivityApplication to be returned.</param>
	public ActivityApplication this[long applicationId]
	{
		get
		{
			if (m_IdMap.ContainsKey(applicationId))
			{
				return m_IdMap[applicationId];
			}
			return null;
		}
	}

	/// <summary>Returns the <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityApplication" /> for the specified application name.</summary>
	/// <param name="applicationName">The name of the ActivityApplication to be returned.</param>
	public ActivityApplication this[string applicationName]
	{
		get
		{
			if (m_NameMap.ContainsKey(applicationName))
			{
				return m_NameMap[applicationName];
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
		objManager.ThrowIfNotAdmin();
		m_objManager = objManager;
		m_ActivityApplications = new List<ActivityApplication>();
		m_IdMap = new Dictionary<long, ActivityApplication>();
		m_NameMap = new Dictionary<string, ActivityApplication>(StringComparer.OrdinalIgnoreCase);
	}

	internal void Populate()
	{
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping[] mapping = Microsoft.Office.Server.ActivityFeed.ActivityApplicationSchema.Mapping;
		int[] colPos = new int[1];
		using SqlDataReader sqlDataReader = Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.CallGet(mapping, colPos, new object[1] { m_objManager.PartitionID }, "activityFeed_GetActivityApplications", m_objManager);
		if (sqlDataReader != null && sqlDataReader.HasRows)
		{
			while (sqlDataReader.Read())
			{
				ActivityApplication activityApp = new ActivityApplication(m_objManager, sqlDataReader);
				Add(activityApp);
			}
		}
	}

	internal ActivityApplicationsCollection(ActivityManager objManager)
	{
		Initialize(objManager);
		Populate();
	}

	/// <summary>Removes all <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityApplication" /> objects from the collection.</summary>
	public void Clear()
	{
		for (int i = 0; i < m_ActivityApplications.Count; i = checked(i + 1))
		{
			m_ActivityApplications[i].Dispose();
		}
		m_ActivityApplications.Clear();
		m_IdMap.Clear();
		m_NameMap.Clear();
	}

	/// <summary>Clears the collection and then repopulates it from the social database.</summary>
	public void Refresh()
	{
		Clear();
		Populate();
	}

	/// <summary>Creates a new <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityApplication" /> in this collection and returns it.</summary>
	/// <param name="applicationName"></param>
	public ActivityApplication Create(string applicationName)
	{
		m_objManager.ThrowIfNotAdmin();
		m_objManager.ThrowIfNotAllowSchemaChanges();
		ActivityApplication activityApplication = new ActivityApplication(m_objManager);
		activityApplication.ApplicationName = applicationName;
		Add(activityApplication);
		return activityApplication;
	}

	internal void Add(ActivityApplication activityApp)
	{
		m_objManager.ThrowIfNotAdmin();
		if (!m_ActivityApplications.Contains(activityApp))
		{
			m_ActivityApplications.Add(activityApp);
			if (activityApp.ApplicationId != -1)
			{
				m_IdMap.Add(activityApp.ApplicationId, activityApp);
			}
			m_NameMap.Add(activityApp.ApplicationName, activityApp);
		}
	}

	/// <summary>Removes the specified <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityApplication" /> object.</summary>
	/// <param name="activityApp">The ActivityApplication to be removed.</param>
	public void Remove(ActivityApplication activityApp)
	{
		m_objManager.ThrowIfNotAdmin();
		m_objManager.ThrowIfNotAllowSchemaChanges();
		throw new NotImplementedException();
	}

	internal void RemoveAt(int i)
	{
		m_objManager.ThrowIfNotAdmin();
		throw new NotImplementedException();
	}

	/// <summary>Returns an enumerator that can iterate through the collection.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator<ActivityApplication> GetEnumerator()
	{
		if (m_ActivityApplications == null)
		{
			throw new InvalidGetOperationException("Object is either not bound to or has changed within the database.");
		}
		return m_ActivityApplications.GetEnumerator();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	IEnumerator IEnumerable.GetEnumerator()
	{
		if (m_ActivityApplications == null)
		{
			throw new InvalidGetOperationException("Object is either not bound to or has changed within the database.");
		}
		return ((IEnumerable)m_ActivityApplications).GetEnumerator();
	}
}
