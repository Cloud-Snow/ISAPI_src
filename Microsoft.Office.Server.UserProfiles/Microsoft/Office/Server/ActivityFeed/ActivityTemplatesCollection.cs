using System;
using System.Collections;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityTemplate" /> objects.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ActivityTemplatesCollection : IEnumerable<ActivityTemplate>, IEnumerable
{
	internal ActivityManager m_objManager;

	internal ActivityType m_ActivityType;

	private List<ActivityTemplate> m_ActivityTemplates;

	private Dictionary<long, ActivityTemplate> m_IdMap;

	private Dictionary<string, ActivityTemplate> m_IsMultivaluedMap;

	/// <summary>Gets a count of items in the collection.</summary>
	public int Count
	{
		get
		{
			if (m_ActivityTemplates == null)
			{
				return 0;
			}
			return m_ActivityTemplates.Count;
		}
	}

	/// <summary>Gets the ActivityTemplate object in the collection with the specified identifier.</summary>
	/// <param name="activityTemplateId">The identifier for the ActivityTemplate to be returned.</param>
	public ActivityTemplate this[long activityTemplateId]
	{
		get
		{
			if (m_IdMap.ContainsKey(activityTemplateId))
			{
				return m_IdMap[activityTemplateId];
			}
			return null;
		}
	}

	/// <summary>Gets the ActivityTemplate object in the collection with the specified string value for the IsMultivalued property.</summary>
	/// <param name="multivalued">The value of the IsMultivalued property of the ActivityTemplate to be returned. Use either bool.TrueString or bool.FalseString for this parameter.</param>
	public ActivityTemplate this[string multivalued]
	{
		get
		{
			if (m_IsMultivaluedMap.ContainsKey(multivalued))
			{
				return m_IsMultivaluedMap[multivalued];
			}
			return null;
		}
	}

	internal void Initialize(ActivityManager objManager, ActivityType activityType)
	{
		if (objManager == null)
		{
			throw new ArgumentNullException("objManager");
		}
		if (activityType == null)
		{
			throw new ArgumentNullException("activityType");
		}
		m_objManager = objManager;
		m_ActivityType = activityType;
		m_ActivityTemplates = new List<ActivityTemplate>();
		m_IdMap = new Dictionary<long, ActivityTemplate>();
		m_IsMultivaluedMap = new Dictionary<string, ActivityTemplate>();
	}

	internal void Populate()
	{
		using SqlDataReader sqlDataReader = Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.CallGet(Microsoft.Office.Server.ActivityFeed.ActivityTemplateSchema.Mapping, new int[2] { 0, 2 }, new object[2] { m_objManager.PartitionID, m_ActivityType.ActivityTypeId }, "activityFeed_GetActivityTemplates", m_objManager);
		if (sqlDataReader != null && sqlDataReader.HasRows)
		{
			while (sqlDataReader.Read())
			{
				ActivityTemplate activityTemplate = new ActivityTemplate(m_objManager, m_ActivityType, sqlDataReader);
				Add(activityTemplate);
			}
		}
	}

	internal ActivityTemplatesCollection(ActivityManager objManager, ActivityType activityType)
	{
		Initialize(objManager, activityType);
		Populate();
	}

	/// <summary>Static method that creates a key that enables searching within an ActivityTemplatesCollection object.</summary>
	/// <param name="isMultivalued">A value indicating whether the ActivityTemplate defines display for multiple values.</param>
	public static string CreateKey(bool isMultivalued)
	{
		return isMultivalued.ToString();
	}

	/// <summary>Removes all elements from the collection.</summary>
	public void Clear()
	{
		for (int i = 0; i < m_ActivityTemplates.Count; i = checked(i + 1))
		{
			m_ActivityTemplates[i].Dispose();
		}
		m_ActivityTemplates.Clear();
		m_IdMap.Clear();
		m_IsMultivaluedMap.Clear();
	}

	/// <summary>Clears and repopulates the collection from the social database.</summary>
	public void Refresh()
	{
		Clear();
		Populate();
	}

	/// <summary>Creates a new ActivityTemplate object in this collection and returns it.</summary>
	/// <param name="isMultivalued">A value indicating whether the ActivityTemplate defines the display for multiple values.</param>
	public ActivityTemplate Create(bool isMultivalued)
	{
		m_objManager.ThrowIfNotAllowSchemaChanges();
		ActivityTemplate activityTemplate = new ActivityTemplate(m_objManager, m_ActivityType);
		activityTemplate.IsMultivalued = isMultivalued;
		Add(activityTemplate);
		return activityTemplate;
	}

	internal void Add(ActivityTemplate activityTemplate)
	{
		if (!m_ActivityTemplates.Contains(activityTemplate))
		{
			m_ActivityTemplates.Add(activityTemplate);
			if (activityTemplate.ActivityTemplateId != -1)
			{
				m_IdMap.Add(activityTemplate.ActivityTemplateId, activityTemplate);
			}
			m_IsMultivaluedMap.Add(CreateKey(activityTemplate.IsMultivalued), activityTemplate);
		}
	}

	/// <summary>Removes the specified ActivityTemplate object from the collection.</summary>
	/// <param name="activityTemplate">The ActivityTemplate to be removed from the collection.</param>
	public void Remove(ActivityTemplate activityTemplate)
	{
		m_objManager.ThrowIfNotAllowSchemaChanges();
		if (m_ActivityTemplates == null)
		{
			throw new InvalidDeleteOperationException("Object is either not bound to or has changed within the database.");
		}
		int num = m_ActivityTemplates.IndexOf(activityTemplate);
		if (num < 0 || num >= m_ActivityTemplates.Count)
		{
			throw new ArgumentOutOfRangeException();
		}
		RemoveAt(num);
	}

	internal void RemoveAt(int i)
	{
		if (m_ActivityTemplates == null)
		{
			throw new InvalidDeleteOperationException("Object is either not bound to or has changed within the database.");
		}
		if (i < 0 || i >= m_ActivityTemplates.Count)
		{
			throw new ArgumentOutOfRangeException();
		}
		ActivityTemplate activityTemplate = m_ActivityTemplates[i];
		m_IdMap.Remove(activityTemplate.ActivityTemplateId);
		m_IsMultivaluedMap.Remove(CreateKey(activityTemplate.IsMultivalued));
		activityTemplate.Remove();
		m_ActivityTemplates.RemoveAt(i);
	}

	/// <summary>Saves all changes to the collection to the social database.</summary>
	public void Commit()
	{
		m_objManager.ThrowIfNotAllowSchemaChanges();
		if (m_ActivityTemplates != null)
		{
			for (int i = 0; i < m_ActivityTemplates.Count; i = checked(i + 1))
			{
				m_ActivityTemplates[i].Commit();
			}
		}
	}

	/// <summary>Gets an enumerator for iterating through the collection.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator<ActivityTemplate> GetEnumerator()
	{
		if (m_ActivityTemplates == null)
		{
			throw new InvalidGetOperationException("Object is either not bound to or has changed within the database.");
		}
		return m_ActivityTemplates.GetEnumerator();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	IEnumerator IEnumerable.GetEnumerator()
	{
		if (m_ActivityTemplates == null)
		{
			throw new InvalidGetOperationException("Object is either not bound to or has changed within the database.");
		}
		return ((IEnumerable)m_ActivityTemplates).GetEnumerator();
	}
}
