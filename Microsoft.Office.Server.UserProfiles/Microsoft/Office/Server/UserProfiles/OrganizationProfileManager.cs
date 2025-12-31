using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Creates, removes, manages, and retrieves data from <see cref="T:Microsoft.Office.Server.UserProfiles.OrganizationProfile" /> objects.</summary>
[Obsolete("This class is no longer supported.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class OrganizationProfileManager : ProfileManagerBase
{
	/// <summary>Returns the root organization of the current server or service context.</summary>
	public OrganizationProfile RootOrganization
	{
		get
		{
			OrganizationProfile result = null;
			OrganizationProfile[] rootOrganizations = GetRootOrganizations(includeUserRooted: false);
			if (rootOrganizations.Length > 0)
			{
				result = GetOrganizationProfile(rootOrganizations[0].RecordId);
			}
			return result;
		}
	}

	public override long Count
	{
		get
		{
			if (!base.IsProfileAdmin)
			{
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfileManager_cs18"));
			}
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = base.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_GetOrganizationProfileCount");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@organizationCount", SqlDbType.BigInt);
			sqlParameter.Direction = ParameterDirection.Output;
			try
			{
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
				return (long)sqlParameter.Value;
			}
			catch (Exception)
			{
				return 0L;
			}
		}
	}

	internal OrganizationProfileManager()
		: this(SPServiceContext.Current)
	{
	}

	internal OrganizationProfileManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
		: base(userProfileApplicationProxy, partitionID)
	{
	}

	internal OrganizationProfileManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, bool ignorePrivacy, bool isWithinProfileSync)
		: base(userProfileApplicationProxy, partitionID, ignorePrivacy, isWithinProfileSync)
	{
	}

	/// <summary>Initializes a new instance of the OrganizationProfileManager class using the specified server context.</summary>
	/// <param name="serverContext"></param>
	[Obsolete("ServerContext parameter is obsolete, use SPServiceContext instead.")]
	public OrganizationProfileManager(ServerContext serverContext)
		: this(serverContext?.ServiceContext)
	{
	}

	/// <summary>Initializes a new instance of the OrganizationProfileManager class using the specified service context.</summary>
	/// <param name="serviceContext"></param>
	public OrganizationProfileManager(SPServiceContext serviceContext)
		: base(serviceContext)
	{
	}

	/// <summary>Returns an organization profile with the specified record identifier as a <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileBase" />.</summary>
	/// <param name="recordId"></param>
	public override ProfileBase GetProfile(long recordId)
	{
		return new OrganizationProfile(this, recordId);
	}

	internal override ProfileBase GetSafeProfile(SqlDataReader dr)
	{
		try
		{
			if (dr["OrganizationID"] == DBNull.Value || dr["OrganizationGuid"] == DBNull.Value)
			{
				return null;
			}
			int profileSubtypeId;
			try
			{
				profileSubtypeId = (int)dr["OrganizationProfileSubtypeID"];
			}
			catch (IndexOutOfRangeException)
			{
				profileSubtypeId = (int)dr["ProfileSubtypeID"];
			}
			long recordID = (long)dr["OrganizationID"];
			string displayName = null;
			if (dr["OrganizationDisplayName"] != DBNull.Value)
			{
				displayName = (string)dr["OrganizationDisplayName"];
			}
			Guid orgId = (Guid)dr["OrganizationGuid"];
			ProfileType parentType = ProfileType.Organization;
			if (dr["ParentType"] != DBNull.Value)
			{
				parentType = (ProfileType)Convert.ToInt16(dr["ParentType"], NumberFormatInfo.InvariantInfo);
			}
			long parentRecordId = (long)dr["ParentRecordID"];
			int childrenCount = (int)dr["ChildrenCount"];
			return new OrganizationProfile(this, null, profileSubtypeId, recordID, orgId, displayName, parentType, parentRecordId, childrenCount);
		}
		catch (Exception)
		{
			return null;
		}
	}

	/// <summary>Removes the specified organization profile from the user profile database.</summary>
	/// <param name="profile"></param>
	public override void RemoveProfile(ProfileBase profile)
	{
		if (profile == null)
		{
			throw new ArgumentNullException("profile");
		}
		RemoveOrganizationProfile(profile.RecordId);
	}

	internal override ProfileBase CreateProfileWithBulkProperties(long importExportId, string profileId, Hashtable properties)
	{
		throw new InvalidOperationException();
	}

	internal OrganizationProfile[] GetRootOrganizations(bool includeUserRooted)
	{
		List<OrganizationProfile> list = new List<OrganizationProfile>();
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = base.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_GetRootOrganization");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			if (includeUserRooted)
			{
				sqlCommand.Parameters.Add("@IncludeUserRooted", SqlDbType.Bit).Value = 1;
			}
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				if (sqlDataReader != null)
				{
					while (sqlDataReader.Read())
					{
						OrganizationProfile item = (OrganizationProfile)GetSafeProfile(sqlDataReader);
						list.Add(item);
					}
				}
			}
			catch (SqlException)
			{
				throw new UserProfileException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_OrganizationProfile_cs03"), new object[1] { sqlCommand.CommandText }));
			}
		}
		return list.ToArray();
	}

	internal Dictionary<Guid, OrganizationProfile> GetBulkOrganizationProfileByUserID(List<long> userRecordList, out Dictionary<object, List<Guid>> userOrgMapping)
	{
		Dictionary<Guid, OrganizationProfile> dictionary = new Dictionary<Guid, OrganizationProfile>();
		userOrgMapping = new Dictionary<object, List<Guid>>();
		checked
		{
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				string dbSchema;
				SqlSession profileDatabaseSqlSession = base.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(dbSchema, "proc_GetOrganizationMembershipsForUsers");
				sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
				sqlCommand.Parameters.Add("@correlationGuid", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				for (int i = 0; i < userRecordList.Count && i < 200; i++)
				{
					sqlCommand.Parameters.Add("@userRecordId" + (i + 1).ToString(CultureInfo.InvariantCulture), SqlDbType.BigInt).Value = userRecordList[i];
				}
				try
				{
					using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
					if (sqlDataReader != null)
					{
						while (sqlDataReader.Read())
						{
							long num = (long)sqlDataReader["RecordId"];
							List<Guid> value = null;
							if (!userOrgMapping.TryGetValue(num, out value))
							{
								value = new List<Guid>();
								userOrgMapping.Add(num, value);
							}
							Guid item = (Guid)sqlDataReader["OrganizationGuid"];
							if (!value.Contains(item))
							{
								value.Add(item);
							}
						}
						if (sqlDataReader.NextResult())
						{
							while (sqlDataReader.Read())
							{
								OrganizationProfile organizationProfile = (OrganizationProfile)GetSafeProfile(sqlDataReader);
								dictionary.Add(organizationProfile.ID, organizationProfile);
							}
						}
					}
				}
				catch (SqlException)
				{
					throw new UserProfileException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_OrganizationProfile_cs03"), new object[1] { sqlCommand.CommandText }));
				}
			}
			return dictionary;
		}
	}

	/// <summary>Creates an organization profile with the specified <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileSubtype" /> and the specified <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileBase" />.</summary>
	/// <param name="subtype"></param>
	/// <param name="parentProfile"></param>
	public OrganizationProfile CreateOrganizationProfile(ProfileSubtype subtype, ProfileBase parentProfile)
	{
		if (subtype == null)
		{
			throw new ArgumentNullException("subtype");
		}
		SPUtility.ValidateFormDigest();
		if (!base.IsProfileAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		if (subtype.ProfileType != ProfileType.Organization)
		{
			throw new UserProfileException(StringResourceManager.GetString("Exception_OrganizationProfileManager_cs05"));
		}
		OrganizationProfile organizationProfile = null;
		if (parentProfile == null)
		{
			organizationProfile = RootOrganization;
			if (organizationProfile != null)
			{
				throw new UserProfileException(StringResourceManager.GetString("Exception_OrganizationProfileManager_cs04"));
			}
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = base.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_CreateOrganization");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@ProfileName", SqlDbType.NVarChar, 250).Value = (string.IsNullOrEmpty(subtype.Name) ? ProfileSubtypeManager.GetDefaultProfileName(ProfileType.Organization) : subtype.Name);
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@RecordID", SqlDbType.BigInt);
		sqlParameter.Direction = ParameterDirection.Output;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			organizationProfile = new OrganizationProfile(this, (long)sqlParameter.Value);
			organizationProfile.Parent = parentProfile;
			return organizationProfile;
		}
		catch (SqlException)
		{
			throw new UserProfileException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_OrganizationProfile_cs03"), new object[1] { sqlCommand.CommandText }));
		}
	}

	/// <summary>Removes an organization profile with the specified record identifier from the user profile database.</summary>
	/// <param name="recordID"></param>
	public void RemoveOrganizationProfile(long recordID)
	{
		SPUtility.ValidateFormDigest();
		OrganizationProfile organizationProfile = GetOrganizationProfile(recordID);
		if (organizationProfile == null)
		{
			return;
		}
		if (!organizationProfile.CheckEditPermission(Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUser(organizationProfile.UserProfileManager)))
		{
			throw new UnauthorizedAccessException();
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = base.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_RemoveOrganization");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@RecordID", SqlDbType.BigInt).Value = recordID;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException)
		{
			throw new UserProfileException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_OrganizationProfile_cs03"), new object[1] { sqlCommand.CommandText }));
		}
	}

	/// <summary>Returns an organization profile with the specified record identifier.</summary>
	/// <param name="recordId"></param>
	public OrganizationProfile GetOrganizationProfile(long recordId)
	{
		if (recordId <= 0)
		{
			return null;
		}
		OrganizationProfile organizationProfile = new OrganizationProfile(this, recordId);
		if (!organizationProfile.IsValid)
		{
			return null;
		}
		return organizationProfile;
	}

	internal OrganizationProfile GetOrganizationProfile(Guid orgID)
	{
		OrganizationProfile organizationProfile = new OrganizationProfile(this, null, orgID);
		if (!organizationProfile.IsValid)
		{
			return null;
		}
		return organizationProfile;
	}

	/// <summary>Returns changes made to organization profile properties that have been recorded in the change log.</summary>
	public override UserProfileChangeCollection GetChanges()
	{
		OrganizationProfileChangeQuery changeQuery = new OrganizationProfileChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true);
		return GetChanges(changeQuery);
	}

	/// <summary>Returns changes at a specified location in the change log that have been made to organization profile properties and recorded in the change log.</summary>
	/// <param name="changeToken"></param>
	public override UserProfileChangeCollection GetChanges(UserProfileChangeToken changeToken)
	{
		OrganizationProfileChangeQuery organizationProfileChangeQuery = new OrganizationProfileChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true);
		organizationProfileChangeQuery.ChangeTokenStart = changeToken;
		return GetChanges(organizationProfileChangeQuery);
	}

	/// <summary>Returns changes defined by the specified change query that have been made to organization profile properties and recorded in the change log.</summary>
	/// <param name="changeQuery"></param>
	public override UserProfileChangeCollection GetChanges(ProfileBaseChangeQuery changeQuery)
	{
		if (changeQuery == null)
		{
			throw new ArgumentNullException("changeQuery");
		}
		if (!(changeQuery is OrganizationProfileChangeQuery))
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfileChanges_cs2"), new object[2] { "changeQuery", "OrganizationProfileChangeQuery" }));
		}
		return ProfileBase.GetChanges(this, 0, changeQuery);
	}
}
