using System;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Defines the formatting of an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEvent" /> object within a specific locale.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ActivityTemplate
{
	private ActivityManager m_objManager;

	private ActivityType m_ActivityType;

	private bool m_isNew;

	private bool m_isDirty;

	private bool m_withinFill;

	private long m_ActivityTemplateId = -1L;

	private Guid m_PartitionId = Guid.Empty;

	private long m_ActivityTypeId = -1L;

	private string m_TitleFormatLocStringResourceFile;

	private string m_TitleFormatLocStringName;

	private bool m_IsMultivalued;

	private DateTime m_CreationTime = DateTime.UtcNow;

	private DateTime m_LastUpdateTime = DateTime.UtcNow;

	private string m_CreatedBy = string.Empty;

	private string m_ModifiedBy = string.Empty;

	/// <summary>Gets the identifier for this ActivityTemplate.</summary>
	public long ActivityTemplateId
	{
		get
		{
			return m_ActivityTemplateId;
		}
		private set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_ActivityTemplateId = value;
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

	/// <summary>Gets the identifier of the <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> with which this ActivityTemplate is associated.</summary>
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

	/// <summary>Gets or sets a value for the name of the resource file that contains the localized string or strings that are used to define the display for this event.</summary>
	public string TitleFormatLocStringResourceFile
	{
		get
		{
			return m_TitleFormatLocStringResourceFile;
		}
		set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_TitleFormatLocStringResourceFile = value;
		}
	}

	/// <summary>Gets or sets a value for the name of the localized string in the resource file that you are using to define the display for an ActivityEvent.</summary>
	public string TitleFormatLocStringName
	{
		get
		{
			return m_TitleFormatLocStringName;
		}
		set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_TitleFormatLocStringName = value;
		}
	}

	internal string TitleDisplayFormat => Microsoft.Office.Server.ActivityFeed.Utilities.GetResourceString(TitleFormatLocStringResourceFile, TitleFormatLocStringName, checked((uint)CultureInfo.CurrentUICulture.LCID));

	/// <summary>Gets or sets a value indicating whether the <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEvent" /> object whose display this ActivityTemplate defines contains multiple values for the display.</summary>
	public bool IsMultivalued
	{
		get
		{
			return m_IsMultivalued;
		}
		set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAllowSchemaChanges();
			}
			m_isDirty = true;
			m_IsMultivalued = value;
		}
	}

	/// <summary>Gets the DateTime object representing the time when this ActivityTemplate was created.</summary>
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

	/// <summary>Gets or sets a DateTime object indicating when this ActivityTemplate was last updated.</summary>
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

	/// <summary>Gets a string value representing the name of the entity that created this ActivityTemplate.</summary>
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

	/// <summary>Gets a string value representing the name of the entity that last modified this ActivityTemplate.</summary>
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

	internal void Initialize(ActivityManager objManager, ActivityType activityType, bool isNew)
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
		m_isNew = isNew;
		m_CreatedBy = m_objManager.CurrentUserName;
		m_ModifiedBy = m_objManager.CurrentUserName;
		m_PartitionId = m_objManager.PartitionID;
		m_ActivityTypeId = activityType.ActivityTypeId;
	}

	/// <summary>Releases unmanaged resources used by this ActivityTemplate.</summary>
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
			m_ActivityType = null;
		}
	}

	internal ActivityTemplate(ActivityManager objManager, ActivityType activityType)
	{
		Initialize(objManager, activityType, isNew: true);
		m_isDirty = true;
	}

	internal ActivityTemplate(ActivityManager objManager, ActivityType activityType, SqlDataReader sqlRecord)
	{
		Initialize(objManager, activityType, isNew: false);
		Parse(sqlRecord);
	}

	private void Parse(SqlDataReader sqlRecord)
	{
		m_withinFill = true;
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 0, ref m_PartitionId);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 1, ref m_ActivityTemplateId);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 2, ref m_ActivityTypeId);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 3, ref m_CreationTime);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 4, ref m_LastUpdateTime);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 5, ref m_TitleFormatLocStringName);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 6, ref m_TitleFormatLocStringResourceFile);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 7, ref m_IsMultivalued);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 8, ref m_CreatedBy);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 9, ref m_ModifiedBy);
		m_withinFill = false;
		m_isDirty = false;
	}

	/// <summary>Removes this ActivityTemplate from the social database.</summary>
	public void Remove()
	{
		m_objManager.ThrowIfNotAllowSchemaChanges();
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.DeleteOne(Microsoft.Office.Server.ActivityFeed.ActivityTemplateSchema.Mapping, this, "activityFeed_DeleteActivityTemplates", m_objManager);
		Dispose();
	}

	/// <summary>Commits all changes to this ActivityTemplate to the social database.</summary>
	public void Commit()
	{
		m_objManager.ThrowIfNotAllowSchemaChanges();
		if (m_isNew)
		{
			Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.InsertOrUpdateOne(Microsoft.Office.Server.ActivityFeed.ActivityTemplateSchema.Mapping, this, "activityFeed_InsertActivityTemplates", m_objManager, isInsert: true);
			Refresh(discardChanges: false);
		}
		else
		{
			Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.InsertOrUpdateOne(Microsoft.Office.Server.ActivityFeed.ActivityTemplateSchema.Mapping, this, "activityFeed_UpdateActivityTemplates", m_objManager, isInsert: false);
		}
		m_isNew = false;
		m_isDirty = false;
	}

	/// <summary>Repopulates this ActivityTemplate with data from the social database.</summary>
	/// <param name="discardChanges">A Boolean value that determines whether any changes that have been made to this object will be discarded before refreshing from the database.</param>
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
		using (SqlDataReader sqlDataReader = Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.CallGet(Microsoft.Office.Server.ActivityFeed.ActivityTemplateSchema.Mapping, new int[3] { 0, 2, 7 }, new object[3] { m_objManager.PartitionID, m_ActivityType.ActivityTypeId, m_IsMultivalued }, "activityFeed_GetActivityTemplates", m_objManager))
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
