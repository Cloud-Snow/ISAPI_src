using System;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents one change to a profile.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ProfileBaseChange
{
	private long m_recordId;

	private long m_eventId;

	private ChangeTypes m_changeType;

	private ObjectTypes m_objectType;

	private DateTime m_eventTime;

	private IPrivacyPolicyItem m_policy;

	private int m_itemSecurity = 16;

	private ProfileBase m_profile;

	private ProfileManagerBase m_profileManager;

	internal ProfileManagerBase ProfileManager
	{
		get
		{
			return m_profileManager;
		}
		set
		{
			m_profileManager = value;
		}
	}

	internal long RecordId
	{
		get
		{
			return m_recordId;
		}
		set
		{
			m_recordId = value;
		}
	}

	/// <summary>Gets the event identifier associated with the change.</summary>
	public long Id
	{
		get
		{
			return m_eventId;
		}
		internal set
		{
			m_eventId = value;
		}
	}

	/// <summary>Gets the type of change that was made to the profile.</summary>
	public ChangeTypes ChangeType
	{
		get
		{
			return m_changeType;
		}
		internal set
		{
			m_changeType = value;
		}
	}

	/// <summary>Gets the type of object on which the change was made.</summary>
	public ObjectTypes ObjectType
	{
		get
		{
			return m_objectType;
		}
		internal set
		{
			m_objectType = value;
		}
	}

	/// <summary>Gets the UTC time when the change occurred.</summary>
	public DateTime EventTime
	{
		get
		{
			return m_eventTime;
		}
		internal set
		{
			m_eventTime = value;
		}
	}

	/// <summary>Gets the privacy policy, if any, used by the type of object that was changed.</summary>
	public IPrivacyPolicyItem PrivacyPolicy
	{
		get
		{
			return m_policy;
		}
		internal set
		{
			m_policy = value;
		}
	}

	internal int ItemSecurity => m_itemSecurity;

	/// <summary>Gets the profile whose data has changed.</summary>
	public ProfileBase ChangedProfile
	{
		get
		{
			if (m_profile == null)
			{
				m_profile = m_profileManager.GetProfile(RecordId);
			}
			return m_profile;
		}
		internal set
		{
			m_profile = value;
		}
	}

	internal ProfileBaseChange(ProfileManagerBase profileManager, SqlDataReader reader, ProfileBase profile)
	{
		ProfileManager = profileManager;
		m_profile = profile;
		if (reader == null)
		{
			ULS.SendTraceTag(963010871u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileBaseChange.ProfileBaseChange(): reader is null");
			throw new ArgumentNullException("reader");
		}
		Id = (long)reader["EventId"];
		RecordId = (long)reader["RecordId"];
		ChangeType = (ChangeTypes)reader["ChangeType"];
		EventTime = (DateTime)reader["EventTime"];
		ObjectType = (ObjectTypes)reader["ObjectType"];
		if (reader["ItemSecurity"] != null && reader["ItemSecurity"] != DBNull.Value)
		{
			m_itemSecurity = (int)reader["ItemSecurity"];
		}
	}
}
