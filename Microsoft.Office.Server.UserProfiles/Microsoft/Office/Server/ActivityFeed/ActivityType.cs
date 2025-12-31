using System;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Defines the display of <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEvent" /> objects that belong to this type.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ActivityType
{
	private ActivityManager m_objManager;

	private ActivityApplication m_Application;

	private bool m_isNew;

	private bool m_isDirty;

	private bool m_withinFill;

	private long m_ActivityTypeId = -1L;

	private Guid m_PartitionId = Guid.Empty;

	private long m_ApplicationId = -1L;

	private string m_ActivityTypeName = string.Empty;

	private string m_ActivityTypeNameLocStringResourceFile;

	private string m_ActivityTypeNameLocStringName;

	private string m_Description = string.Empty;

	private DateTime m_CreationTime = DateTime.UtcNow;

	private DateTime m_LastUpdateTime = DateTime.UtcNow;

	private bool m_IsSoftDeleted;

	private bool m_AllowRollup;

	private bool m_IsConsolidated;

	private bool m_IsPublished;

	private int m_GatheringInterval = 3600;

	private int m_ItemTimeToLive = 86400;

	private string m_CreatedBy = string.Empty;

	private string m_ModifiedBy = string.Empty;

	private ActivityTemplatesCollection m_ActivityTemplates;

	/// <summary>Gets the identifier for this ActivityType.</summary>
	public long ActivityTypeId
	{
		get
		{
			return m_ActivityTypeId;
		}
		private set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_ActivityTypeId = value;
		}
	}

	/// <summary>Gets the identifier of the current data partition.</summary>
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
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_PartitionId = value;
		}
	}

	/// <summary>Gets the application identifier for the <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityApplication" /> that contains this ActivityType.</summary>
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
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_ApplicationId = value;
		}
	}

	/// <summary>Gets or sets the name of this ActivityType.</summary>
	public string ActivityTypeName
	{
		get
		{
			return m_ActivityTypeName;
		}
		set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_ActivityTypeName = value;
		}
	}

	/// <summary>Gets or sets a value for the name of the resource file that contains the localized string or strings that are used to define the display for this event.</summary>
	public string ActivityTypeNameLocStringResourceFile
	{
		get
		{
			return m_ActivityTypeNameLocStringResourceFile;
		}
		set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_ActivityTypeNameLocStringResourceFile = value;
		}
	}

	/// <summary>Gets or sets a value for the name of the localized string in the resource file that you are using to define the display for <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEvent" /> objects in this ActivityType.</summary>
	public string ActivityTypeNameLocStringName
	{
		get
		{
			return m_ActivityTypeNameLocStringName;
		}
		set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_ActivityTypeNameLocStringName = value;
		}
	}

	internal string ActivityTypeDisplayName => Microsoft.Office.Server.ActivityFeed.Utilities.GetResourceString(ActivityTypeNameLocStringResourceFile, ActivityTypeNameLocStringName, checked((uint)CultureInfo.CurrentUICulture.LCID));

	/// <summary>Gets or sets a description for this ActivityType.</summary>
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
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_Description = value;
		}
	}

	/// <summary>Gets the DateTime object representing the time when this ActivityType was created.</summary>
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
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_CreationTime = value;
		}
	}

	/// <summary>Gets or sets a DateTime indicating when this ActivityType was last updated.</summary>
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
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_LastUpdateTime = value;
		}
	}

	/// <summary>Gets or sets a value indicating whether this ActivityType has been marked for deletion in the social database.</summary>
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
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_IsSoftDeleted = value;
		}
	}

	public bool AllowRollup
	{
		get
		{
			return m_AllowRollup;
		}
		set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_AllowRollup = value;
		}
	}

	public bool IsConsolidated
	{
		get
		{
			return m_IsConsolidated;
		}
		set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_IsConsolidated = value;
		}
	}

	/// <summary>Gets or sets a value indicating whether this ActivityType has been published.</summary>
	public bool IsPublished
	{
		get
		{
			return m_IsPublished;
		}
		set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_IsPublished = value;
		}
	}

	public int GatheringInterval
	{
		get
		{
			return m_GatheringInterval;
		}
		set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_GatheringInterval = value;
		}
	}

	public int ItemTimeToLive
	{
		get
		{
			return m_ItemTimeToLive;
		}
		set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_ItemTimeToLive = value;
		}
	}

	/// <summary>Gets a string value representing the name of the entity that created this ActivityType.</summary>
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
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_CreatedBy = value;
		}
	}

	/// <summary>Gets a string value representing the name of the entity that created this ActivityType.</summary>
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
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_ModifiedBy = value;
		}
	}

	/// <summary>Gets a collection of <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityTemplate" /> objects for this ActivityType.</summary>
	public ActivityTemplatesCollection ActivityTemplates
	{
		get
		{
			if (m_ActivityTemplates == null)
			{
				m_ActivityTemplates = new ActivityTemplatesCollection(m_objManager, this);
			}
			return m_ActivityTemplates;
		}
	}

	internal void Initialize(ActivityManager objManager, ActivityApplication application, bool isNew)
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
		m_isNew = isNew;
		m_CreatedBy = m_objManager.CurrentUserName;
		m_ModifiedBy = m_objManager.CurrentUserName;
		m_PartitionId = m_objManager.PartitionID;
		if (application != null)
		{
			m_ApplicationId = application.ApplicationId;
		}
	}

	/// <summary>Releases unmanaged resources used by this ActivityType.</summary>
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
			if (m_ActivityTemplates != null)
			{
				m_ActivityTemplates.Clear();
			}
			m_ActivityTemplates = null;
		}
	}

	internal ActivityType(ActivityManager objManager, ActivityApplication application)
	{
		Initialize(objManager, application, isNew: true);
		m_isDirty = true;
	}

	internal ActivityType(ActivityManager objManager, ActivityApplication application, SqlDataReader sqlRecord)
	{
		Initialize(objManager, application, isNew: false);
		Parse(sqlRecord);
	}

	private void Parse(SqlDataReader sqlRecord)
	{
		m_withinFill = true;
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 0, ref m_PartitionId);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 1, ref m_ActivityTypeId);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 2, ref m_ApplicationId);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 3, ref m_ActivityTypeName);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 4, ref m_ActivityTypeNameLocStringResourceFile);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 5, ref m_ActivityTypeNameLocStringName);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 6, ref m_Description);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 7, ref m_CreationTime);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 8, ref m_LastUpdateTime);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 9, ref m_AllowRollup);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 10, ref m_IsConsolidated);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 11, ref m_IsPublished);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 12, ref m_GatheringInterval);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 13, ref m_ItemTimeToLive);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 14, ref m_CreatedBy);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 15, ref m_ModifiedBy);
		m_withinFill = false;
		m_isDirty = false;
	}

	internal static ActivityType GetActivityType(ActivityManager objManager, long activityTypeId)
	{
		if (objManager == null)
		{
			throw new ArgumentNullException("objManager");
		}
		using (SqlDataReader sqlDataReader = Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.CallGet(Microsoft.Office.Server.ActivityFeed.ActivityTypeSchema.Mapping, new int[2] { 0, 1 }, new object[2] { objManager.PartitionID, activityTypeId }, "activityFeed_GetActivityTypes", objManager))
		{
			if (sqlDataReader == null)
			{
				return null;
			}
			if (sqlDataReader.HasRows && sqlDataReader.Read())
			{
				return new ActivityType(objManager, null, sqlDataReader);
			}
		}
		return null;
	}

	internal static ActivityType GetActivityType(ActivityManager objManager, string activityTypeName)
	{
		if (objManager == null)
		{
			throw new ArgumentNullException("objManager");
		}
		using (SqlDataReader sqlDataReader = Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.CallGet(Microsoft.Office.Server.ActivityFeed.ActivityTypeSchema.Mapping, new int[2] { 0, 3 }, new object[2] { objManager.PartitionID, activityTypeName }, "activityFeed_GetActivityTypes", objManager))
		{
			if (sqlDataReader == null)
			{
				return null;
			}
			if (sqlDataReader.HasRows && sqlDataReader.Read())
			{
				return new ActivityType(objManager, null, sqlDataReader);
			}
		}
		return null;
	}

	/// <summary>Removes this ActivityType from the social database.</summary>
	public void Remove()
	{
		m_objManager.ThrowIfNotAllowSchemaChanges();
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.DeleteOne(Microsoft.Office.Server.ActivityFeed.ActivityTypeSchema.Mapping, this, "activityFeed_DeleteActivityTypes", m_objManager);
		Dispose();
	}

	/// <summary>Commits all changes to this ActivityType to the social database.</summary>
	public void Commit()
	{
		m_objManager.ThrowIfNotAllowSchemaChanges();
		if (m_isNew)
		{
			Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.InsertOrUpdateOne(Microsoft.Office.Server.ActivityFeed.ActivityTypeSchema.Mapping, this, "activityFeed_InsertActivityTypes", m_objManager, isInsert: true);
			Refresh(discardChanges: false);
			if (m_ActivityTemplates != null)
			{
				m_ActivityTemplates.Commit();
			}
		}
		else if (m_isDirty)
		{
			Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.InsertOrUpdateOne(Microsoft.Office.Server.ActivityFeed.ActivityTypeSchema.Mapping, this, "activityFeed_UpdateActivityTypes", m_objManager, isInsert: false);
			if (m_ActivityTemplates != null)
			{
				m_ActivityTemplates.Commit();
			}
		}
		m_isNew = false;
		m_isDirty = false;
	}

	/// <summary>Repopulates this ActivityType with data from the social database.</summary>
	/// <param name="discardChanges"></param>
	public void Refresh(bool discardChanges)
	{
		m_objManager.ThrowIfNotAllowSchemaChanges();
		if (m_isNew)
		{
			return;
		}
		if (m_isDirty && !discardChanges)
		{
			throw new InvalidGetOperationException("dirty");
		}
		using (SqlDataReader sqlDataReader = ((m_Application == null || m_ApplicationId == -1) ? Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.CallGet(Microsoft.Office.Server.ActivityFeed.ActivityTypeSchema.Mapping, new int[2] { 0, 3 }, new object[2] { m_objManager.PartitionID, m_ActivityTypeName }, "activityFeed_GetActivityTypes", m_objManager) : Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.CallGet(Microsoft.Office.Server.ActivityFeed.ActivityTypeSchema.Mapping, new int[3] { 0, 2, 3 }, new object[3] { m_objManager.PartitionID, m_ApplicationId, m_ActivityTypeName }, "activityFeed_GetActivityTypes", m_objManager)))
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
