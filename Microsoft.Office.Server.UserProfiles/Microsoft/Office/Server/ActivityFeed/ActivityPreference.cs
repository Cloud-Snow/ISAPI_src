using System;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Defines the ActivityType objects whose events an entity wants to see in a feed.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ActivityPreference
{
	private ActivityManager m_objManager;

	private bool m_isNew;

	private bool m_isDirty;

	private long m_EntityId = -1L;

	private Guid m_PartitionId = Guid.Empty;

	private long m_ActivityTypeId = -1L;

	/// <summary>Gets the identifier of the <see cref="T:Microsoft.Office.Server.ActivityFeed.Entity" /> object whose preference is stored in this ActivityPreference object.</summary>
	public long EntityId
	{
		get
		{
			return m_EntityId;
		}
		private set
		{
			m_isDirty = true;
			m_EntityId = value;
		}
	}

	/// <summary>Gets the identifier for the current data partition.</summary>
	public Guid PartitionId
	{
		get
		{
			return m_PartitionId;
		}
		private set
		{
			m_isDirty = true;
			m_PartitionId = value;
		}
	}

	/// <summary>Gets the identifier of the <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> object associated with this ActivityPreference.</summary>
	public long ActivityTypeId
	{
		get
		{
			return m_ActivityTypeId;
		}
		private set
		{
			m_isDirty = true;
			m_ActivityTypeId = value;
		}
	}

	internal void Initialize(ActivityManager objManager, bool isNew)
	{
		if (objManager == null)
		{
			throw new ArgumentNullException("objManager");
		}
		m_objManager = objManager;
		m_isNew = isNew;
		m_PartitionId = m_objManager.PartitionID;
		m_EntityId = objManager.CurrentUserId;
	}

	/// <summary>Releases all unmanaged resources used by this object.</summary>
	public void Dispose()
	{
		Dispose(disposing: true);
		GC.SuppressFinalize(this);
	}

	private void Dispose(bool disposing)
	{
		if (disposing)
		{
			m_objManager = null;
		}
	}

	internal ActivityPreference(ActivityManager objManager, long activityTypeId)
	{
		Initialize(objManager, isNew: true);
		m_isDirty = true;
		m_ActivityTypeId = activityTypeId;
	}

	internal ActivityPreference(ActivityManager objManager, SqlDataReader sqlRecord)
	{
		Initialize(objManager, isNew: false);
		Parse(sqlRecord);
	}

	private void Parse(SqlDataReader sqlRecord)
	{
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 0, ref m_PartitionId);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 1, ref m_EntityId);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 2, ref m_ActivityTypeId);
		m_isDirty = false;
	}

	/// <summary>Removes this ActivityPreference object from the social database.</summary>
	public void Remove()
	{
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.DeleteOne(Microsoft.Office.Server.ActivityFeed.ActivityPreferenceSchema.Mapping, this, "activityFeed_DeleteIfExistsActivityPreference", m_objManager);
		Dispose();
	}

	/// <summary>Commits all changes to the ActivityPreference object to the social database.</summary>
	public void Commit()
	{
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.InsertOrUpdateOne(Microsoft.Office.Server.ActivityFeed.ActivityPreferenceSchema.Mapping, this, "activityFeed_InsertIfNotExistsActivityPreference", m_objManager, isInsert: true);
		m_isNew = false;
		m_isDirty = false;
	}

	/// <summary>Repopulates the ActivityPreference with information from the social database.</summary>
	/// <param name="discardChanges">A value indicating whether any changes to the ActivityPreference should be discarded before refreshing. If this value is false and changes have not been committed to the database, then an <see cref="T:Microsoft.Office.Server.ActivityFeed.InvalidGetOperationException" /> exception is thrown.</param>
	public void Refresh(bool discardChanges)
	{
		if (m_isNew)
		{
			return;
		}
		if (m_isDirty && !discardChanges)
		{
			throw new InvalidGetOperationException("dirty");
		}
		using (SqlDataReader sqlDataReader = Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.CallGet(Microsoft.Office.Server.ActivityFeed.ActivityPreferenceSchema.Mapping, new int[3] { 0, 1, 2 }, new object[3] { m_objManager.PartitionID, m_objManager.CurrentUserId, m_ActivityTypeId }, "activityFeed_GetActivityPreferences", m_objManager))
		{
			if (sqlDataReader == null)
			{
				throw new InvalidGetOperationException("Object is either not bound to or has changed within the database.");
			}
			if (sqlDataReader.HasRows && sqlDataReader.Read())
			{
				Parse(sqlDataReader);
				return;
			}
		}
		throw new InvalidGetOperationException("Object is either not bound to or has changed within the database.");
	}
}
