using System;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Manages a collection of <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> objects.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ActivityApplication
{
	private ActivityManager m_objManager;

	private bool m_isNew;

	private bool m_isDirty;

	private bool m_withinFill;

	private long m_ApplicationId = -1L;

	private Guid m_PartitionId = Guid.Empty;

	private string m_ApplicationName = string.Empty;

	private string m_Description = string.Empty;

	private DateTime m_CreationTime = DateTime.UtcNow;

	private DateTime m_LastUpdateTime = DateTime.UtcNow;

	private bool m_IsSoftDeleted;

	private string m_CreatedBy = string.Empty;

	private string m_ModifiedBy = string.Empty;

	private ActivityTypesCollection m_ActivityTypes;

	/// <summary>Gets the identifier for this ActivityApplication.</summary>
	public long ApplicationId
	{
		get
		{
			return m_ApplicationId;
		}
		private set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAdmin();
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_ApplicationId = value;
		}
	}

	/// <summary>Gets the partition identifier associated with this ActivityApplication.</summary>
	public Guid PartitionId
	{
		get
		{
			return m_PartitionId;
		}
		private set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAdmin();
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_PartitionId = value;
		}
	}

	/// <summary>Gets or sets the name of this ActivityApplication object.</summary>
	public string ApplicationName
	{
		get
		{
			return m_ApplicationName;
		}
		set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAdmin();
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_ApplicationName = value;
		}
	}

	/// <summary>Gets or sets a description for this ActivityApplication.</summary>
	public string Description
	{
		get
		{
			return m_Description;
		}
		set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAdmin();
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_Description = value;
		}
	}

	/// <summary>Gets the DateTime object representing the time when this ActivityApplication was created.</summary>
	public DateTime CreationTime
	{
		get
		{
			return m_CreationTime;
		}
		private set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAdmin();
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_CreationTime = value;
		}
	}

	/// <summary>Gets or sets a DateTime object representing the time when this ActivityApplication was last updated.</summary>
	public DateTime LastUpdateTime
	{
		get
		{
			return m_LastUpdateTime;
		}
		set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAdmin();
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_LastUpdateTime = value;
		}
	}

	/// <summary>Gets or sets a value indicating whether this ActivityApplication object has been marked for deletion in the social database.</summary>
	public bool IsSoftDeleted
	{
		get
		{
			return m_IsSoftDeleted;
		}
		set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAdmin();
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_IsSoftDeleted = value;
		}
	}

	/// <summary>Gets the name of the entity that created this ActivityApplication object.</summary>
	public string CreatedBy
	{
		get
		{
			return m_CreatedBy;
		}
		private set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAdmin();
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_CreatedBy = value;
		}
	}

	/// <summary>Gets the name of the entity that last modified this ActivityApplication object.</summary>
	public string ModifiedBy
	{
		get
		{
			return m_ModifiedBy;
		}
		private set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAdmin();
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_ModifiedBy = value;
		}
	}

	/// <summary>A collection of <see cref="T:Microsoft.Office.Server.ActivityType" /> objects that this ActivityApplication manages.</summary>
	/// <returns>A collection of <see cref="T:Microsoft.Office.Server.ActivityType" /> objects.
	///  </returns>
	public ActivityTypesCollection ActivityTypes
	{
		get
		{
			m_objManager.ThrowIfNotAdmin();
			if (m_ActivityTypes == null)
			{
				m_ActivityTypes = new ActivityTypesCollection(m_objManager, this);
			}
			return m_ActivityTypes;
		}
	}

	internal void Initialize(ActivityManager objManager, bool isNew)
	{
		if (objManager == null)
		{
			throw new ArgumentNullException("objManager");
		}
		objManager.ThrowIfNotAdmin();
		m_objManager = objManager;
		m_isNew = isNew;
		m_CreatedBy = m_objManager.CurrentUserName;
		m_ModifiedBy = m_objManager.CurrentUserName;
		m_PartitionId = m_objManager.PartitionID;
	}

	/// <summary>Releases unmanaged resources used by this ActivityApplication object.</summary>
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
			if (m_ActivityTypes != null)
			{
				m_ActivityTypes.Clear();
			}
			m_ActivityTypes = null;
		}
	}

	internal ActivityApplication(ActivityManager objManager)
	{
		Initialize(objManager, isNew: true);
		m_isDirty = true;
	}

	internal ActivityApplication(ActivityManager objManager, SqlDataReader sqlRecord)
	{
		Initialize(objManager, isNew: false);
		Parse(sqlRecord);
	}

	private void Parse(SqlDataReader sqlRecord)
	{
		m_withinFill = true;
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 0, ref m_PartitionId);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 1, ref m_ApplicationId);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 2, ref m_ApplicationName);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 3, ref m_Description);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 4, ref m_CreationTime);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 5, ref m_LastUpdateTime);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 6, ref m_CreatedBy);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 7, ref m_ModifiedBy);
		m_withinFill = false;
		m_isDirty = false;
	}

	/// <summary>Removes this ActivityApplication object from the social database.</summary>
	public void Remove()
	{
		m_objManager.ThrowIfNotAdmin();
		m_objManager.ThrowIfNotAllowSchemaChanges();
		throw new NotImplementedException();
	}

	/// <summary>Commits this ActivityApplication object to the social database. </summary>
	public void Commit()
	{
		m_objManager.ThrowIfNotAdmin();
		m_objManager.ThrowIfNotAllowSchemaChanges();
		if (m_isNew)
		{
			Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.InsertOrUpdateOne(Microsoft.Office.Server.ActivityFeed.ActivityApplicationSchema.Mapping, this, "activityFeed_InsertActivityApplications", m_objManager, isInsert: true);
			Refresh(discardChanges: false);
			if (m_ActivityTypes != null)
			{
				m_ActivityTypes.Commit();
			}
		}
		else if (m_isDirty)
		{
			Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.InsertOrUpdateOne(Microsoft.Office.Server.ActivityFeed.ActivityApplicationSchema.Mapping, this, "activityFeed_UpdateActivityApplications", m_objManager, isInsert: false);
			if (m_ActivityTypes != null)
			{
				m_ActivityTypes.Commit();
			}
		}
		m_isNew = false;
		m_isDirty = false;
	}

	/// <summary>Reloads this ActivityApplication object from the social database.</summary>
	/// <param name="discardChanges">A value determining whether any uncommitted changes should be discarded from the object before refreshing from the database.</param>
	public void Refresh(bool discardChanges)
	{
		m_objManager.ThrowIfNotAdmin();
		m_objManager.ThrowIfNotAllowSchemaChanges();
		if (m_isNew)
		{
			return;
		}
		if (m_isDirty && !discardChanges)
		{
			throw new InvalidGetOperationException("dirty");
		}
		using (SqlDataReader sqlDataReader = Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.CallGet(Microsoft.Office.Server.ActivityFeed.ActivityApplicationSchema.Mapping, new int[2] { 0, 2 }, new object[2] { m_objManager.PartitionID, m_ApplicationName }, "activityFeed_GetActivityApplications", m_objManager))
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
