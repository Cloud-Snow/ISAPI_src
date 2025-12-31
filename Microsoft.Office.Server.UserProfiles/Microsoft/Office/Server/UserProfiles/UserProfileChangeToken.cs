using System;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the unique sequential location of a change within the change log, and a point in time in the change history.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class UserProfileChangeToken
{
	private const char chSeparator = ';';

	private int m_version;

	private DateTime m_changeTime;

	private long m_eventId;

	private ProfileType m_profileType;

	internal DateTime ChangeTime
	{
		get
		{
			return m_changeTime;
		}
		set
		{
			m_changeTime = value;
		}
	}

	internal long EventId
	{
		get
		{
			return m_eventId;
		}
		set
		{
			m_eventId = value;
		}
	}

	internal int Version
	{
		get
		{
			return m_version;
		}
		set
		{
			m_version = value;
		}
	}

	internal ProfileType ProfileType
	{
		get
		{
			return m_profileType;
		}
		set
		{
			m_profileType = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileChangeToken" /> class.</summary>
	public UserProfileChangeToken()
	{
		m_version = 1;
		m_changeTime = new DateTime(1753, 1, 1);
	}

	internal UserProfileChangeToken(UserProfileChangeCollection changeCollection, UserProfileChangeToken originalToken)
	{
		Version = 1;
		if (changeCollection.Count == 0)
		{
			if (originalToken != null)
			{
				ChangeTime = originalToken.ChangeTime;
				EventId = originalToken.EventId;
				Version = originalToken.Version;
			}
			else
			{
				EventId = 0L;
				ChangeTime = new DateTime(1753, 1, 1);
			}
		}
		else
		{
			ProfileBaseChange profileBaseChange = changeCollection[checked(changeCollection.Count - 1)];
			EventId = profileBaseChange.Id;
			ChangeTime = profileBaseChange.EventTime;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileChangeToken" /> class.</summary>
	/// <param name="eventId"></param>
	/// <param name="changeTime"></param>
	public UserProfileChangeToken(long eventId, DateTime changeTime)
	{
		m_version = 1;
		m_eventId = eventId;
		m_changeTime = changeTime;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileChangeToken" /> class with the specified name. </summary>
	/// <param name="changeToken">The unique change token of the user profile that has changed.</param>
	public UserProfileChangeToken(string changeToken)
		: this()
	{
		if (!string.IsNullOrEmpty(changeToken))
		{
			LoadChangeTokenFromString(changeToken);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileChangeToken" /> class with the specified System.DateTime object. </summary>
	/// <param name="date">A System.DateTime object.</param>
	public UserProfileChangeToken(DateTime date)
		: this()
	{
		m_changeTime = date;
		if (m_changeTime.Year < 1753)
		{
			m_changeTime = new DateTime(1753, 1, 1);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileChangeToken" /> class.</summary>
	/// <param name="serverContext"></param>
	/// <param name="profileType"></param>
	[Obsolete("ServerContext parameter is obsolete, use SPServiceContext instead.")]
	public UserProfileChangeToken(ServerContext serverContext, ProfileType profileType)
		: this(serverContext?.ServiceContext, profileType)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileChangeToken" /> class.</summary>
	/// <param name="serviceContext"></param>
	/// <param name="profileType"></param>
	public UserProfileChangeToken(SPServiceContext serviceContext, ProfileType profileType)
	{
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext);
		Initialize(proxy, partitionID, profileType);
	}

	internal UserProfileChangeToken(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, Guid partitionID, ProfileType profileType)
	{
		Initialize(proxy, partitionID, profileType);
	}

	private void Initialize(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, Guid partitionID, ProfileType profileType)
	{
		Version = 1;
		ProfileType = profileType;
		GetCurrentChangeTime(proxy, profileType, partitionID);
	}

	private void LoadChangeTokenFromString(string changeToken)
	{
		char[] separator = new char[1] { ';' };
		string[] array = changeToken.Split(separator);
		for (int i = 0; i < array.Length; i = checked(i + 1))
		{
			try
			{
				switch (i)
				{
				case 0:
					m_version = int.Parse(array[i], CultureInfo.InvariantCulture);
					break;
				case 1:
					m_eventId = long.Parse(array[i], CultureInfo.InvariantCulture);
					break;
				case 2:
					m_changeTime = DateTime.Parse(array[i], CultureInfo.InvariantCulture);
					break;
				default:
					throw new ArgumentException(StringResourceManager.GetString("Exception_UserProfileChanges_cs0"), "changeToken");
				}
			}
			catch (Exception innerException)
			{
				throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfileChanges_cs1"), new object[1] { i.ToString(CultureInfo.InvariantCulture) }), innerException);
			}
		}
		if (array.Length != 3)
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_UserProfileChanges_cs0"), "changeToken");
		}
		if (m_version != 1)
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_UserProfileChanges_cs0"), "changeToken");
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		return m_version.ToString(CultureInfo.InvariantCulture) + ';' + m_eventId.ToString(CultureInfo.InvariantCulture) + ';' + m_changeTime.ToString(CultureInfo.InvariantCulture);
	}

	/// <summary>Returns a value indicating whether the specified object is identical to this change token.</summary>
	/// <param name="obj"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override bool Equals(object obj)
	{
		if (obj == null)
		{
			return false;
		}
		UserProfileChangeToken userProfileChangeToken = obj as UserProfileChangeToken;
		if (GetType().Equals(obj.GetType()) && EventId.Equals(userProfileChangeToken.EventId) && ChangeTime.Equals(userProfileChangeToken.ChangeTime))
		{
			return Version.Equals(userProfileChangeToken.Version);
		}
		return false;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override int GetHashCode()
	{
		return EventId.GetHashCode();
	}

	private void GetCurrentChangeTime(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, ProfileType profileType, Guid partitionID)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = proxy.GetProfileDatabaseSqlSession(partitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetCurrentChangeToken");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
		sqlCommand.Parameters.Add("@ProfileTypeID", SqlDbType.SmallInt).Value = profileType;
		using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand, CommandBehavior.CloseConnection);
		if (sqlDataReader.Read())
		{
			m_changeTime = sqlDataReader.GetDateTime(0);
			m_eventId = sqlDataReader.GetInt64(1);
		}
		else
		{
			m_changeTime = new DateTime(1753, 1, 1);
			m_eventId = 0L;
		}
		sqlDataReader.Close();
	}
}
