using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the abstract class for all profile manager objects (including UserProfileManager and OrganizationProfileManager).</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public abstract class ProfileManagerBase
{
	private static readonly string[] _spSearchProfile = new string[3] { "proc_Profile_SearchUser", "proc_Profile_SearchOrganization", "proc_Profile_SearchMemberGroup" };

	private static readonly string[] _spSearchProfileHierarchy = new string[2] { "proc_Profile_SearchUserHierarchy", "proc_Profile_SearchOrganizationHierarchy" };

	private static readonly string[] _spResolveProfile = new string[3] { "proc_Profile_ResolveUser", "proc_Profile_ResolveOrganization", "proc_Profile_ResolveMemberGroup" };

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_userProfileApplicationProxy;

	private UserFormat m_Format = UserFormat.UNKNOWN;

	private Guid m_partitionID;

	internal bool m_bIgnorePrivacy;

	private bool m_bIsWithinProfileSync;

	private bool? m_bIsAppProfileAdmin = null;

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy UserProfileApplicationProxy
	{
		get
		{
			if (m_userProfileApplicationProxy == null)
			{
				throw new UserProfileApplicationNotAvailableException("ProfileBaseManager.UserProfileApplicationProxy");
			}
			return m_userProfileApplicationProxy;
		}
	}

	internal Guid PartitionID => m_partitionID;

	internal PropertyDataTypeCollection PropertyDataTypes => PropertyDataTypeCollection.Get(UserProfileApplicationProxy, PartitionID);

	internal ProfileSubtypeManager ProfileSubtypeManager => ProfileSubtypeManager.Get(UserProfileApplicationProxy, PartitionID);

	internal Microsoft.Office.Server.SiteContext SiteInfoObject => new Microsoft.Office.Server.SiteContext(UserProfileApplicationProxy);

	internal bool IgnoreUserPrivacy => m_bIgnorePrivacy;

	internal bool IsProfileAdmin => UserProfileApplicationProxy.IsProfileAdmin;

	internal bool IsAppProfileAdmin
	{
		get
		{
			if (!m_bIsAppProfileAdmin.HasValue)
			{
				m_bIsAppProfileAdmin = SPAppRequestContext.Current != null && SPAppRequestContext.Current.IsAppOnlyRequest && Microsoft.Office.Server.UserProfiles.SPSocialPermissionProvider.VerifyAppAccess(SPAppPrincipalPermissionKind.Manage);
			}
			return m_bIsAppProfileAdmin.Value;
		}
	}

	internal bool IsWithinProfileSync => m_bIsWithinProfileSync;

	/// <summary>Gets the account name format.</summary>
	public UserFormat AccountNameFormat
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			if (m_Format == UserFormat.UNKNOWN)
			{
				m_Format = GetAccountFormat();
			}
			return m_Format;
		}
	}

	/// <summary>Gets the collection of defined profile properties, not including sections.</summary>
	[Obsolete("PropertyCollection is replaced by ProfileSubtypePropertyManager. Use ProfilePropertyManager to retrieve proper ProfileSubtypePropertyManager.")]
	public PropertyCollection Properties
	{
		get
		{
			if (this is UserProfileManager)
			{
				return new PropertyCollection(UserProfileApplicationProxy, PartitionID, ProfileSubtypeManager.GetDefaultProfileName(ProfileType.User), fIncludeSection: false);
			}
			if (this is MemberGroupManager)
			{
				return new PropertyCollection(UserProfileApplicationProxy, PartitionID, ProfileSubtypeManager.GetDefaultProfileName(ProfileType.Group), fIncludeSection: false);
			}
			if (this is OrganizationProfileManager)
			{
				return new PropertyCollection(UserProfileApplicationProxy, PartitionID, ProfileSubtypeManager.GetDefaultProfileName(ProfileType.Organization), fIncludeSection: false);
			}
			return null;
		}
	}

	/// <summary>Gets the collection of defined profile properties, including sections.</summary>
	[Obsolete("PropertyCollection is replaced by ProfileSubtypePropertyManager. Use ProfilePropertyManager to retrieve proper ProfileSubtypePropertyManager.")]
	public PropertyCollection PropertiesWithSection
	{
		get
		{
			if (this is UserProfileManager)
			{
				return new PropertyCollection(UserProfileApplicationProxy, PartitionID, ProfileSubtypeManager.GetDefaultProfileName(ProfileType.User), fIncludeSection: true);
			}
			if (this is MemberGroupManager)
			{
				return new PropertyCollection(UserProfileApplicationProxy, PartitionID, ProfileSubtypeManager.GetDefaultProfileName(ProfileType.Group), fIncludeSection: true);
			}
			if (this is OrganizationProfileManager)
			{
				return new PropertyCollection(UserProfileApplicationProxy, PartitionID, ProfileSubtypeManager.GetDefaultProfileName(ProfileType.Organization), fIncludeSection: true);
			}
			return null;
		}
	}

	/// <summary>Gets the default ProfileSubtypePropertyManager.</summary>
	public ProfileSubtypePropertyManager DefaultProfileSubtypeProperties
	{
		get
		{
			ProfilePropertyManager profilePropertyManager = ProfilePropertyManager.Get(UserProfileApplicationProxy, PartitionID);
			if (this is UserProfileManager)
			{
				return profilePropertyManager.GetProfileSubtypeProperties(ProfileSubtypeManager.GetDefaultProfileName(ProfileType.User));
			}
			if (this is MemberGroupManager)
			{
				return profilePropertyManager.GetProfileSubtypeProperties(ProfileSubtypeManager.GetDefaultProfileName(ProfileType.Group));
			}
			if (this is OrganizationProfileManager)
			{
				return profilePropertyManager.GetProfileSubtypeProperties(ProfileSubtypeManager.GetDefaultProfileName(ProfileType.Organization));
			}
			return null;
		}
	}

	public abstract long Count { get; }

	/// <summary>Gets the current change token for this profile type.</summary>
	public UserProfileChangeToken CurrentChangeToken
	{
		get
		{
			if (this is UserProfileManager)
			{
				return new UserProfileChangeToken(UserProfileApplicationProxy, PartitionID, ProfileType.User);
			}
			if (this is OrganizationProfileManager)
			{
				return new UserProfileChangeToken(UserProfileApplicationProxy, PartitionID, ProfileType.Organization);
			}
			return null;
		}
	}

	internal ProfileManagerBase(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		ValidateLicensing();
		m_userProfileApplicationProxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext);
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		m_partitionID = rawPartitionID;
	}

	internal ProfileManagerBase(SPServiceContext serviceContext, bool ignorePrivacy)
		: this(serviceContext)
	{
		m_bIgnorePrivacy = ignorePrivacy;
	}

	internal ProfileManagerBase(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		ValidateLicensing();
		m_userProfileApplicationProxy = userProfileApplicationProxy;
		m_partitionID = partitionID;
	}

	internal ProfileManagerBase(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, bool ignorePrivacy)
		: this(userProfileApplicationProxy, partitionID)
	{
		m_bIgnorePrivacy = ignorePrivacy;
	}

	internal ProfileManagerBase(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, bool ignorePrivacy, bool isWithinProfileSync)
		: this(userProfileApplicationProxy, partitionID, ignorePrivacy)
	{
		m_bIsWithinProfileSync = isWithinProfileSync;
	}

	private static void ValidateLicensing()
	{
		if (Licensing.HasExpired)
		{
			string text = StringResourceManager.GetString(LocStringId.MultiPage_TrialExpired_Text);
			ULS.SendTraceTag(1731293027u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, text);
			throw new SPException(text);
		}
	}

	internal static bool CanManagePeople(SPServiceContext serviceContext)
	{
		return CanManagePeople(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext));
	}

	internal static bool CanManagePeople(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy)
	{
		if (userProfileApplicationProxy.CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageProfiles))
		{
			return Microsoft.Office.Server.UserProfiles.SPSocialPermissionProvider.VerifyAppAccess(SPAppPrincipalPermissionKind.Manage);
		}
		return false;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	private UserFormat GetAccountFormat()
	{
		UserFormat result = UserFormat.NTAccountName;
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_GetUserFormat");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				if (sqlDataReader.Read())
				{
					if (sqlDataReader.GetInt32(0) == 1)
					{
						result = UserFormat.NTAccountName;
					}
					else if (sqlDataReader.GetInt32(0) == 3)
					{
						result = UserFormat.UserPrincipalName;
					}
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1920364662u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileManager.GetAccountFormat() Exception: {0}", ex);
				throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfileManager_cs4"));
			}
		}
		return result;
	}

	internal abstract ProfileBase CreateProfileWithBulkProperties(long importExportId, string profileId, Hashtable properties);

	/// <summary>Returns the profile associated with the specified record identifier.</summary>
	/// <param name="recordId"></param>
	public abstract ProfileBase GetProfile(long recordId);

	internal abstract ProfileBase GetSafeProfile(SqlDataReader dr);

	/// <summary>Removes the specified profile.</summary>
	/// <param name="profile"></param>
	public abstract void RemoveProfile(ProfileBase profile);

	/// <summary>Returns all changes made to a profile type that are recorded in the user profile change logs.</summary>
	public abstract UserProfileChangeCollection GetChanges();

	/// <summary>Returns changes made to a profile type that are located at a specific location in the user profile change logs.</summary>
	/// <param name="changeToken"></param>
	public abstract UserProfileChangeCollection GetChanges(UserProfileChangeToken changeToken);

	/// <summary>Returns changes made to a profile type that are defined by a <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileBaseChangeQuery" /> object and recorded in the user profile change logs.</summary>
	/// <param name="changeQuery"></param>
	public abstract UserProfileChangeCollection GetChanges(ProfileBaseChangeQuery changeQuery);

	/// <summary>Returns an IEnumerator that can be used to iterate through all profiles.</summary>
	public virtual IEnumerator GetEnumerator()
	{
		if (this is UserProfileManager profileManager)
		{
			return new Microsoft.Office.Server.UserProfiles.ProfileEnumerator<UserProfileManager>(profileManager);
		}
		if (this is OrganizationProfileManager profileManager2)
		{
			return new Microsoft.Office.Server.UserProfiles.ProfileEnumerator<OrganizationProfileManager>(profileManager2);
		}
		return null;
	}

	/// <summary>Returns an IEnumerator that can be used to iterate through a specified number of profiles. </summary>
	/// <param name="recordId"></param>
	/// <param name="pageSize"></param>
	public virtual IEnumerator GetEnumerator(long recordId, int pageSize)
	{
		if (!IsProfileAdmin)
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfileManager_cs13"));
		}
		if (this is UserProfileManager profileManager)
		{
			return new Microsoft.Office.Server.UserProfiles.ProfileEnumerator<UserProfileManager>(profileManager, recordId, pageSize);
		}
		if (this is OrganizationProfileManager profileManager2)
		{
			return new Microsoft.Office.Server.UserProfiles.ProfileEnumerator<OrganizationProfileManager>(profileManager2, recordId, pageSize);
		}
		if (this is MemberGroupManager profileManager3)
		{
			return new Microsoft.Office.Server.UserProfiles.ProfileEnumerator<MemberGroupManager>(profileManager3, recordId, pageSize);
		}
		return null;
	}

	/// <summary>Retrieves an array of <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileBase" /> objects of a particular profile type that match the specified search pattern.</summary>
	/// <param name="searchPattern"></param>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public ProfileBase[] Search(string searchPattern)
	{
		if (searchPattern == null)
		{
			throw new ArgumentNullException("searchPattern");
		}
		return Search(new string[1] { searchPattern });
	}

	/// <summary>Retrieves an array of <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileBase" /> objects of a particular profile type that match the specified search patterns.</summary>
	/// <param name="searchPattern"></param>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public ProfileBase[] Search(string[] searchPattern)
	{
		return Search(searchPattern, 0, null);
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public ProfileBase[] Search(string[] searchPattern, int nSubtypeId, bool? bDeleted)
	{
		int num = 0;
		if (this is OrganizationProfileManager)
		{
			num = 1;
		}
		else if (this is MemberGroupManager)
		{
			num = 2;
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, _spSearchProfile[num]);
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@Term1", SqlDbType.NVarChar, 255).Value = searchPattern[0];
		if (searchPattern.Length > 1)
		{
			sqlCommand.Parameters.Add("@Term2", SqlDbType.NVarChar, 255).Value = searchPattern[1];
		}
		if (searchPattern.Length > 2)
		{
			sqlCommand.Parameters.Add("@Term3", SqlDbType.NVarChar, 255).Value = searchPattern[2];
		}
		if (searchPattern.Length > 3)
		{
			sqlCommand.Parameters.Add("@Term4", SqlDbType.NVarChar, 255).Value = searchPattern[3];
		}
		if (searchPattern.Length > 4)
		{
			sqlCommand.Parameters.Add("@Term5", SqlDbType.NVarChar, 255).Value = searchPattern[4];
		}
		if (searchPattern.Length > 5)
		{
			sqlCommand.Parameters.Add("@Term6", SqlDbType.NVarChar, 255).Value = searchPattern[5];
		}
		if (searchPattern.Length > 6)
		{
			sqlCommand.Parameters.Add("@Term7", SqlDbType.NVarChar, 255).Value = searchPattern[6];
		}
		if (searchPattern.Length > 7)
		{
			sqlCommand.Parameters.Add("@Term8", SqlDbType.NVarChar, 255).Value = searchPattern[7];
		}
		if (searchPattern.Length > 8)
		{
			sqlCommand.Parameters.Add("@Term9", SqlDbType.NVarChar, 255).Value = searchPattern[8];
		}
		if (searchPattern.Length > 9)
		{
			sqlCommand.Parameters.Add("@Term10", SqlDbType.NVarChar, 255).Value = searchPattern[9];
		}
		if (searchPattern.Length > 10)
		{
			throw new TooManySearchTermException();
		}
		if (num != 2 && nSubtypeId != 0)
		{
			sqlCommand.Parameters.Add("@ProfileSubtypeID", SqlDbType.Int).Value = nSubtypeId;
		}
		if (num == 0 && bDeleted.HasValue)
		{
			sqlCommand.Parameters.Add("@Deleted", SqlDbType.TinyInt).Value = bDeleted.Value;
		}
		List<ProfileBase> list = new List<ProfileBase>();
		try
		{
			using (SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
			{
				if (sqlDataReader != null)
				{
					PopulateProfiles(sqlDataReader, list);
				}
			}
			return list.ToArray();
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(964309040u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileManager.RetrieveProfiles() Exception: {0}", ex);
			throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfileManager_cs24"));
		}
	}

	/// <summary>Retrieves an array of users and organizations (as <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileBase" /> objects) that match a specified search pattern.</summary>
	/// <param name="org"></param>
	/// <param name="searchPattern"></param>
	[Obsolete("This method is no longer supported.")]
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public ProfileBase[] Search(OrganizationProfile org, string searchPattern)
	{
		if (searchPattern == null)
		{
			throw new ArgumentNullException("searchPattern");
		}
		return Search(org, new string[1] { searchPattern });
	}

	/// <summary>Retrieves an array of users and organizations (as <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileBase" /> objects) that match the specified search patterns.</summary>
	/// <param name="org"></param>
	/// <param name="searchPattern"></param>
	[Obsolete("This method is no longer supported.")]
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public ProfileBase[] Search(OrganizationProfile org, string[] searchPattern)
	{
		OrganizationProfileManager organizationProfileManager = this as OrganizationProfileManager;
		if (!(this is UserProfileManager) && organizationProfileManager == null)
		{
			return null;
		}
		int num = 0;
		if (organizationProfileManager != null)
		{
			num = 1;
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, _spSearchProfileHierarchy[num]);
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@OrgID", SqlDbType.BigInt).Value = org?.RecordId ?? (-1);
		sqlCommand.Parameters.Add("@Term1", SqlDbType.NVarChar, 255).Value = searchPattern[0];
		if (searchPattern.Length > 1)
		{
			sqlCommand.Parameters.Add("@Term2", SqlDbType.NVarChar, 255).Value = searchPattern[1];
		}
		if (searchPattern.Length > 2)
		{
			sqlCommand.Parameters.Add("@Term3", SqlDbType.NVarChar, 255).Value = searchPattern[2];
		}
		if (searchPattern.Length > 3)
		{
			sqlCommand.Parameters.Add("@Term4", SqlDbType.NVarChar, 255).Value = searchPattern[3];
		}
		if (searchPattern.Length > 4)
		{
			sqlCommand.Parameters.Add("@Term5", SqlDbType.NVarChar, 255).Value = searchPattern[4];
		}
		if (searchPattern.Length > 5)
		{
			sqlCommand.Parameters.Add("@Term6", SqlDbType.NVarChar, 255).Value = searchPattern[5];
		}
		if (searchPattern.Length > 6)
		{
			sqlCommand.Parameters.Add("@Term7", SqlDbType.NVarChar, 255).Value = searchPattern[6];
		}
		if (searchPattern.Length > 7)
		{
			sqlCommand.Parameters.Add("@Term8", SqlDbType.NVarChar, 255).Value = searchPattern[7];
		}
		if (searchPattern.Length > 8)
		{
			sqlCommand.Parameters.Add("@Term9", SqlDbType.NVarChar, 255).Value = searchPattern[8];
		}
		if (searchPattern.Length > 9)
		{
			sqlCommand.Parameters.Add("@Term10", SqlDbType.NVarChar, 255).Value = searchPattern[9];
		}
		if (searchPattern.Length > 10)
		{
			throw new TooManySearchTermException();
		}
		List<ProfileBase> list = new List<ProfileBase>();
		try
		{
			using (SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
			{
				if (sqlDataReader != null)
				{
					PopulateProfiles(sqlDataReader, list);
				}
			}
			return list.ToArray();
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(963273074u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileBaseManager.Search() Exception: {0}", ex);
			throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfileManager_cs24"));
		}
	}

	/// <summary>Returns an array of <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileBase" /> objects that match the specified search pattern.</summary>
	/// <param name="searchPattern"></param>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public ProfileBase[] ResolveProfile(string searchPattern)
	{
		int num = 0;
		if (this is OrganizationProfileManager)
		{
			num = 1;
		}
		else if (this is MemberGroupManager)
		{
			num = 2;
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, _spResolveProfile[num]);
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@Term1", SqlDbType.NVarChar, 255).Value = searchPattern;
		List<ProfileBase> list = new List<ProfileBase>();
		try
		{
			using (SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
			{
				if (sqlDataReader != null)
				{
					while (sqlDataReader.Read())
					{
						ProfileBase safeProfile = GetSafeProfile(sqlDataReader);
						list.Add(safeProfile);
					}
				}
			}
			return list.ToArray();
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(964309041u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileManager.ResolveProfile Exception: {0}", ex);
			throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfileManager_cs26"));
		}
	}

	internal virtual void PopulateProfiles(SqlDataReader dr, List<ProfileBase> profiles)
	{
		while (dr.Read())
		{
			ProfileBase safeProfile = GetSafeProfile(dr);
			profiles.Add(safeProfile);
		}
	}
}
