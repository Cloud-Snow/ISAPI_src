using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.SocialData;

/// <summary>Represents an abstract base class that contains methods and properties that enable you to add, delete, retrieve, and manage social data.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public abstract class SocialDataManager
{
	private ProfileLoader m_ProfileLoader;

	private Guid m_partitionID;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private bool? m_isSocialAdmin;

	private ProfileLoader ProfileLoader => m_ProfileLoader;

	internal Guid PartitionID => m_partitionID;

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy UserProfileApplicationProxy => m_UserProfileApplicationProxy;

	public bool IsSocialAdmin
	{
		get
		{
			if (!m_isSocialAdmin.HasValue)
			{
				m_isSocialAdmin = UserProfileApplicationProxy.CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageSocialData);
			}
			return m_isSocialAdmin == true;
		}
	}

	internal SocialDataManager()
		: this(SPServiceContext.Current)
	{
	}

	internal SocialDataManager(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		if (!Microsoft.Office.Server.Administration.UserProfileApplicationProxy.IsAvailable(serviceContext))
		{
			throw new UserProfileApplicationNotAvailableException("UserProfileApplicationNotAvailableException_Logging :: SocialDataManager.SocialDataManager Proxy has no ServiceContext available.");
		}
		m_UserProfileApplicationProxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext);
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		m_partitionID = rawPartitionID;
		m_UserProfileApplicationProxy.DemandUserAccess(m_partitionID, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UseSocialFeatures);
		m_ProfileLoader = ProfileLoader.GetProfileLoader(serviceContext);
	}

	internal SocialDataManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		m_UserProfileApplicationProxy = userProfileApplicationProxy;
		m_partitionID = partitionID;
		m_UserProfileApplicationProxy.DemandUserAccess(m_partitionID, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UseSocialFeatures);
		m_ProfileLoader = ProfileLoader.GetProfileLoader(m_UserProfileApplicationProxy, m_partitionID);
	}

	internal UserProfile GetCurrentUserProfile()
	{
		if (ProfileLoader == null)
		{
			return null;
		}
		return ProfileLoader.GetUserProfile();
	}

	internal long GetCurrentUserProfileRecordId()
	{
		if (ProfileLoader == null)
		{
			return -1L;
		}
		return ProfileLoader.GetUserProfileRecordId();
	}

	/// <summary>Retrieves a user profile corresponding to the specified user record ID.</summary>
	/// <param name="recordID"></param>
	protected UserProfile GetUserProfile(long recordID)
	{
		if (ProfileLoader == null)
		{
			return null;
		}
		try
		{
			return ProfileLoader.GetUserProfileManager().GetUserProfile(recordID);
		}
		catch (UserNotFoundException)
		{
			return null;
		}
	}

	/// <summary>Retrieves a list of user profiles corresponding to the specified list of user record IDs.</summary>
	/// <param name="rgUserRecordIds">A <see cref="T:System.Collections.Generic.List" /> of record IDs corresponding to the user record IDs that are to be returned.</param>
	protected List<UserProfile> GetBulkUserProfiles(List<long> rgUserRecordIds)
	{
		return GetBulkUserProfiles(rgUserRecordIds, includeNullsForUnresolvableUsers: true);
	}

	/// <summary>Retrieves a list of user profiles corresponding to the specified list of user record IDs. </summary>
	/// <param name="rgUserRecordIds">A <see cref="T:System.Collections.Generic.List" /> of record IDs corresponding to the user record IDs that are to be returned.</param>
	/// <param name="includeNullsForUnresolvableUsers">A Boolean value specifying whether a null value will be returned for each record ID whenever a corresponding user profile is not found. This value is true by default.</param>
	protected List<UserProfile> GetBulkUserProfiles(List<long> rgUserRecordIds, bool includeNullsForUnresolvableUsers)
	{
		if (ProfileLoader == null)
		{
			throw new UserProfileException(StringResourceManager.GetString("SocialTag_Exception_1"));
		}
		try
		{
			long lFailedCount = 0L;
			List<UserProfile> bulkUserProfiles = Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserProfiles(ProfileLoader.GetUserProfileManager(), rgUserRecordIds, includeNullsForUnresolvableUsers, ref lFailedCount);
			if (bulkUserProfiles == null)
			{
				throw new UserNotFoundException(StringResourceManager.GetString("Exception_UserProfile_cs9"));
			}
			return bulkUserProfiles;
		}
		catch (UserNotFoundException ex)
		{
			ULS.SendTraceTag(1681221221u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.High, "SocialDataManager.GetBulkUserProfiles() Exception: {0}", ex);
			throw;
		}
	}

	internal static UserProfile[] GetOrgOfUser(UserProfile user)
	{
		List<UserProfile> list = new List<UserProfile>();
		if (user != null)
		{
			list.Add(user);
			UserProfile[] directReports = user.GetDirectReports();
			foreach (UserProfile user2 in directReports)
			{
				list.AddRange(GetOrgOfUser(user2));
			}
		}
		return list.ToArray();
	}

	internal static string GetParamStringForUsers(UserProfile[] users)
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (UserProfile userProfile in users)
		{
			if (userProfile != null)
			{
				stringBuilder.Append(userProfile.RecordId.ToString(CultureInfo.InvariantCulture));
				stringBuilder.Append(' ');
			}
		}
		if (stringBuilder.Length > 0)
		{
			stringBuilder.Remove(checked(stringBuilder.Length - 1), 1);
		}
		return stringBuilder.ToString();
	}

	internal List<T> SecurityTrim<T>(List<T> data) where T : SocialData
	{
		if (data == null)
		{
			throw new ArgumentNullException("data");
		}
		if (IsSocialAdmin)
		{
			return data;
		}
		List<T> list = new List<T>();
		foreach (T datum in data)
		{
			T current = datum;
			if (!current.Owner.IsSelf)
			{
				list.Add(current);
			}
		}
		if (list.Count == 0)
		{
			return data;
		}
		List<Uri> target = list.ConvertAll((T t) => t.Url);
		List<Uri> list2 = Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmer.GetTrimmer(UserProfileApplicationProxy, PartitionID).Trim(target);
		List<T> list3 = new List<T>();
		foreach (T datum2 in data)
		{
			T current2 = datum2;
			if (current2.Owner.IsSelf)
			{
				list3.Add(current2);
			}
			else if (list2.Contains(current2.Url))
			{
				list3.Add(current2);
			}
		}
		return list3;
	}

	internal T SecurityTrim<T>(T item) where T : SocialData
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		List<T> list = new List<T>();
		list.Add(item);
		List<T> list2 = SecurityTrim(list);
		if (list2.Count == 0)
		{
			return null;
		}
		return item;
	}

	internal static long ValidateUsers(Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication, bool performCleanup)
	{
		if (null == userProfileApplication)
		{
			throw new ArgumentNullException("userProfileApplication");
		}
		long num = 0L;
		foreach (Guid partitionID in userProfileApplication.PartitionIDs)
		{
			using SqlCommand sqlCommand = new SqlCommand("dbo.proc_Social_GetUsers");
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			using SqlDataReader sqlDataReader = userProfileApplication.SocialDatabase.SqlSession.ExecuteReader(sqlCommand);
			if (!sqlDataReader.HasRows)
			{
				continue;
			}
			int ordinal = sqlDataReader.GetOrdinal("User_RecordID");
			int ordinal2 = sqlDataReader.GetOrdinal("UserID");
			List<long> list = new List<long>();
			using (SqlCommand sqlCommand2 = new SqlCommand())
			{
				string dbSchema;
				SqlSession profileDatabaseSqlSession = userProfileApplication.GetProfileDatabaseSqlSession(partitionID, out dbSchema);
				sqlCommand2.CommandType = CommandType.StoredProcedure;
				sqlCommand2.SetCommandText(dbSchema, "profile_GetUsers");
				sqlCommand2.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
				sqlCommand2.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				using SqlDataReader sqlDataReader2 = profileDatabaseSqlSession.ExecuteReader(sqlCommand2);
				int ordinal3 = (sqlDataReader2.HasRows ? sqlDataReader2.GetOrdinal("RecordID") : (-1));
				int ordinal4 = (sqlDataReader2.HasRows ? sqlDataReader2.GetOrdinal("UserID") : (-1));
				long num2 = -1L;
				Guid guid = Guid.Empty;
				if (sqlDataReader2.HasRows)
				{
					sqlDataReader2.Read();
					num2 = sqlDataReader2.GetInt64(ordinal3);
					guid = sqlDataReader2.GetGuid(ordinal4);
				}
				while (sqlDataReader.Read())
				{
					long @int = sqlDataReader.GetInt64(ordinal);
					Guid guid2 = sqlDataReader.GetGuid(ordinal2);
					if (!sqlDataReader2.HasRows)
					{
						list.Add(@int);
						continue;
					}
					while (num2 < @int && sqlDataReader2.Read())
					{
						num2 = sqlDataReader2.GetInt64(ordinal3);
						guid = sqlDataReader2.GetGuid(ordinal4);
					}
					if (num2 != @int || !guid.Equals(guid2))
					{
						list.Add(@int);
					}
				}
			}
			if (list.Count > 0)
			{
				ULS.SendTraceTag(1668181811u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.High, "{0} references to the Profile Database from the Social Database could not be resolved after restoring the Social Database for partition '{1}'.  Please make sure the latest Profile Database has been restored so that all social data will be available.  All resolvable social data will continue to be available.", list.Count.ToString(CultureInfo.InvariantCulture), partitionID);
				num = checked(num + list.Count);
				if (performCleanup)
				{
					PurgeUsers(userProfileApplication, partitionID, list);
					ULS.SendTraceTag(1731749494u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.High, "{0} unresolvable references to the Profile Database from the Social Database for partition '{1}' have been purged.", list.Count.ToString(CultureInfo.InvariantCulture), partitionID);
				}
			}
		}
		return num;
	}

	private static void PurgeUsers(Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication, Guid partitionID, List<long> purgableSocialUsers)
	{
		if (null == userProfileApplication)
		{
			throw new ArgumentNullException("userProfileApplication");
		}
		if (purgableSocialUsers == null)
		{
			throw new ArgumentNullException("purgableSocialUsers");
		}
		foreach (long purgableSocialUser in purgableSocialUsers)
		{
			using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialData_BulkDeleteForUser");
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = purgableSocialUser;
			userProfileApplication.SocialDatabase.SqlSession.ExecuteNonQuery(sqlCommand);
		}
	}

	internal static bool MigrateSocialDataUrl(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy, Guid partitionID, string oldUrl, string newUrl)
	{
		if (null == upaProxy)
		{
			throw new ArgumentNullException("upaProxy");
		}
		if (string.IsNullOrEmpty(oldUrl))
		{
			throw new ArgumentNullException("oldUrl");
		}
		if (string.IsNullOrEmpty(newUrl))
		{
			throw new ArgumentNullException("newUrl");
		}
		if (!upaProxy.CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageSocialData))
		{
			throw new UnauthorizedAccessException();
		}
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialData_MigrateSocialDataUrl"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@oldUrl", SqlDbType.VarChar).Value = oldUrl;
			sqlCommand.Parameters.Add("@newUrl", SqlDbType.VarChar).Value = newUrl;
			SqlParameter sqlParameter = new SqlParameter("@success", SqlDbType.Bit);
			sqlParameter.Direction = ParameterDirection.Output;
			sqlCommand.Parameters.Add(sqlParameter);
			upaProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
			if (!(bool)sqlParameter.Value)
			{
				return false;
			}
		}
		return true;
	}

	internal static bool MergeSocialNotes(Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication, Guid partitionID, string oldUrl, string newUrl)
	{
		if (null == userProfileApplication)
		{
			throw new ArgumentNullException("userProfileApplication");
		}
		if (string.IsNullOrEmpty(oldUrl))
		{
			throw new ArgumentNullException("oldUrl");
		}
		if (string.IsNullOrEmpty(newUrl))
		{
			throw new ArgumentNullException("newUrl");
		}
		if (!userProfileApplication.CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageSocialData))
		{
			throw new UnauthorizedAccessException();
		}
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialData_MergeSocialNotes"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@oldUrl", SqlDbType.VarChar).Value = oldUrl;
			sqlCommand.Parameters.Add("@newUrl", SqlDbType.VarChar).Value = newUrl;
			SqlParameter sqlParameter = new SqlParameter("@success", SqlDbType.Bit);
			sqlParameter.Direction = ParameterDirection.Output;
			sqlCommand.Parameters.Add(sqlParameter);
			userProfileApplication.SocialDatabase.SqlSession.ExecuteNonQuery(sqlCommand);
			if (!(bool)sqlParameter.Value)
			{
				return false;
			}
		}
		return true;
	}

	internal static void SkipRows(SqlDataReader sqlRecords, int startIndex)
	{
		if (sqlRecords != null && sqlRecords.HasRows)
		{
			while (startIndex > 0 && sqlRecords.Read())
			{
				startIndex = checked(startIndex - 1);
			}
		}
	}

	internal void BulkDeleteSocialDataOfUser(UserProfile owner)
	{
		if (!IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		if (owner == null)
		{
			throw new ArgumentNullException("owner");
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialData_BulkDeleteForUser");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = owner.RecordId;
		UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
	}

	internal void CompactChangeLogs()
	{
		if (!IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_Admin_CompactChangeLogs");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
	}
}
