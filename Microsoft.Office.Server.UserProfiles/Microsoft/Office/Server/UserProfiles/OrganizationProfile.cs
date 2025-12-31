using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an organization.</summary>
[Obsolete("This class is no longer supported.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class OrganizationProfile : ProfileBase
{
	private OrganizationProfileManager m_objManager;

	private UserProfileManager m_userProfileManager;

	private Dictionary<string, OrganizationProfileValueCollection> m_OrganizationProfileFields;

	private bool m_bInitialized;

	private bool m_bValid;

	private bool m_bMembersInited;

	private bool m_bOrganizationalInfoInited;

	private int m_childrenCount;

	private UserProfile[] m_userMemberships;

	private UserProfile[] m_userLeaders;

	private long m_membersCount = -1L;

	private OrganizationProfile[] m_organizationChildren;

	private OrganizationProfile[] m_organizationSiblings;

	private OrganizationProfile[] m_organizationAncestors;

	public override ProfileManagerBase ProfileManagerBase => m_objManager;

	/// <summary>Gets the OrganizationProfileManager object that created this OrganizationProfile object.</summary>
	public OrganizationProfileManager OrganizationProfileManager => m_objManager;

	/// <summary>Gets a Boolean value that indicates whether this OrganizationProfile object is valid. </summary>
	public bool IsValid
	{
		get
		{
			try
			{
				if (!m_bInitialized)
				{
					Initialize();
				}
				if (m_RecordId <= 0)
				{
					return false;
				}
			}
			catch (OrganizationNotFoundException)
			{
				return false;
			}
			return m_bValid;
		}
	}

	/// <summary>Gets or sets the parent of this organization.</summary>
	public override ProfileBase Parent
	{
		get
		{
			if (IsValid && this["SPS-ParentType"].Value != null && this["SPS-Parent"].Value != DBNull.Value)
			{
				ProfileType profileType = (ProfileType)Convert.ToInt16(this["SPS-ParentType"].Value, NumberFormatInfo.InvariantInfo);
				if (profileType == ProfileType.Organization)
				{
					return m_objManager.GetOrganizationProfile(Convert.ToInt64(this["SPS-Parent"].Value, NumberFormatInfo.InvariantInfo));
				}
				return UserProfileManager.GetUserProfile(Convert.ToInt64(this["SPS-Parent"].Value, NumberFormatInfo.InvariantInfo));
			}
			return null;
		}
		set
		{
			if (value != null && !value.Equals(Parent))
			{
				UserProfile currentUser = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUser(UserProfileManager);
				if (!currentUser.IsProfileAdmin)
				{
					throw new UnauthorizedAccessException();
				}
				this["SPS-ParentType"].Value = (int)value.ProfileType;
				this["SPS-Parent"].Value = value.RecordId;
			}
		}
	}

	/// <summary>Gets or sets the display name of the organization.</summary>
	public override string DisplayName
	{
		get
		{
			if (IsValid)
			{
				return Convert.ToString(this["PreferredName"].Value, CultureInfo.InvariantCulture);
			}
			return null;
		}
		set
		{
			GetProfileField("PreferredName").Value = value;
		}
	}

	public override ProfileType ProfileType => ProfileType.Organization;

	internal sealed override UserProfileManager UserProfileManager => m_userProfileManager;

	internal sealed override Guid PartitionID => UserProfileManager.PartitionID;

	/// <summary>Gets the GUID that uniquely identifies this OrganizationProfile object.</summary>
	public override Guid ID
	{
		get
		{
			if (IsValid)
			{
				return base.ID;
			}
			return Guid.Empty;
		}
	}

	/// <summary>Returns the organization property values of the specified property.</summary>
	/// <param name="propName"></param>
	public OrganizationProfileValueCollection this[string propName]
	{
		get
		{
			Initialize();
			OrganizationProfileValueCollection value = null;
			if (m_OrganizationProfileFields.TryGetValue(propName, out value))
			{
				return value;
			}
			ProfileSubtypeProperty propertyByName = base.Properties.GetPropertyByName(propName);
			if (propertyByName == null)
			{
				return null;
			}
			return GetProfileField(propName);
		}
	}

	/// <summary>Gets a count of members in the organization.</summary>
	public long MembersCount
	{
		get
		{
			if (m_membersCount != -1)
			{
				return m_membersCount;
			}
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				string dbSchema;
				SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(dbSchema, "profile_OrganizationMembersCount");
				sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
				sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				sqlCommand.Parameters.Add("@OrganizationID", SqlDbType.BigInt).Value = base.RecordId;
				SqlParameter sqlParameter = sqlCommand.Parameters.Add("@MembersCount", SqlDbType.BigInt);
				sqlParameter.Direction = ParameterDirection.Output;
				try
				{
					using (profileDatabaseSqlSession.ExecuteReader(sqlCommand))
					{
						if (sqlParameter.Value != null)
						{
							m_membersCount = (long)sqlParameter.Value;
						}
					}
				}
				catch (SqlException ex)
				{
					ULS.SendTraceTag(963273071u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OrganizationProfile.MembersCount Exception: {0}", ex);
					throw new UserProfileException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_OrganizationProfile_cs03"), new object[1] { sqlCommand.CommandText }));
				}
			}
			return m_membersCount;
		}
	}

	/// <summary>Gets a Boolean value indicating whether this OrganizationProfile object has at least one child.</summary>
	public bool HasChildren
	{
		get
		{
			if (IsValid)
			{
				return m_childrenCount > 0;
			}
			return false;
		}
	}

	public override Uri PublicUrl => null;

	internal OrganizationProfile(long recordID)
		: this(null, null, recordID)
	{
	}

	internal OrganizationProfile(OrganizationProfileManager objManager, long recordID)
		: this(objManager, null, recordID)
	{
	}

	internal OrganizationProfile(OrganizationProfileManager objManager, UserProfileManager userManager, Guid guid)
		: this(objManager, userManager, -1L)
	{
		m_Guid = guid;
	}

	internal OrganizationProfile(OrganizationProfileManager objManager, UserProfileManager userManager, long recordID)
	{
		m_RecordId = recordID;
		if (objManager == null)
		{
			m_objManager = new OrganizationProfileManager();
		}
		else
		{
			m_objManager = objManager;
		}
		if (userManager == null)
		{
			if (m_objManager.UserProfileApplicationProxy != null)
			{
				m_userProfileManager = new UserProfileManager(m_objManager.UserProfileApplicationProxy, m_objManager.PartitionID, IgnoreUserPrivacy: false);
			}
		}
		else
		{
			m_userProfileManager = userManager;
		}
	}

	internal OrganizationProfile(OrganizationProfileManager objManager, int profileSubtypeId, long recordID, string displayName, ProfileType parentType, long parentRecordId, int childrenCount)
		: this(objManager, null, profileSubtypeId, recordID, Guid.Empty, displayName, parentType, parentRecordId, childrenCount)
	{
	}

	internal OrganizationProfile(OrganizationProfileManager objManager, UserProfileManager userManager, int profileSubtypeId, long recordID, Guid orgId, string displayName, ProfileType parentType, long parentRecordId, int childrenCount)
		: this(objManager, userManager, recordID)
	{
		m_bInitialized = true;
		m_OrganizationProfileFields = new Dictionary<string, OrganizationProfileValueCollection>(50, StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
		m_Guid = orgId;
		base.ProfileSubtypeId = profileSubtypeId;
		m_childrenCount = childrenCount;
		GetProfileField("PreferredName").SetUnvalidatedValue(displayName);
		GetProfileField("SPS-ParentType").SetUnvalidatedValue(parentType);
		GetProfileField("SPS-Parent").SetUnvalidatedValue(parentRecordId);
		m_bValid = true;
	}

	private void Initialize()
	{
		if (!m_bInitialized)
		{
			m_bInitialized = true;
			m_OrganizationProfileFields = new Dictionary<string, OrganizationProfileValueCollection>(50, StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
			RetrieveOrganizationProperties(base.RecordId, m_Guid);
		}
	}

	private void RetrieveOrganizationProperties(long recordID, Guid orgID)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetOrganizationData");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		try
		{
			if (orgID != Guid.Empty)
			{
				sqlCommand.Parameters.Add("@OrgID", SqlDbType.UniqueIdentifier).Value = orgID;
			}
			else
			{
				sqlCommand.Parameters.Add("@OrgID", SqlDbType.UniqueIdentifier).Value = DBNull.Value;
				sqlCommand.Parameters.Add("@RecordID", SqlDbType.BigInt).Value = recordID;
			}
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows)
			{
				if (sqlDataReader.Read())
				{
					m_RecordId = (long)sqlDataReader["RecordID"];
					base.ProfileSubtypeId = (int)sqlDataReader["ProfileSubtypeID"];
					m_childrenCount = (int)sqlDataReader["ChildrenCount"];
					m_bValid = true;
				}
				if (!sqlDataReader.NextResult())
				{
					return;
				}
				ProfileSubtype profileSubtype = ProfileSubtypeManager.Get(m_objManager.UserProfileApplicationProxy, PartitionID).GetProfileSubtype(base.ProfileSubtypeId);
				if (profileSubtype == null)
				{
					profileSubtype = ProfileSubtypeManager.Get(m_objManager.UserProfileApplicationProxy, PartitionID).GetProfileSubtype(ProfileSubtypeManager.GetDefaultProfileName(ProfileType.Organization));
				}
				while (sqlDataReader.Read())
				{
					ProfileSubtypeProperty propertyByName = profileSubtype.Properties.GetPropertyByName((string)sqlDataReader["PropertyName"]);
					if (propertyByName == null)
					{
						continue;
					}
					object obj = sqlDataReader["PropertyVal"];
					if (obj == null || DBNull.Value == obj)
					{
						continue;
					}
					OrganizationProfileValueCollection profileField = GetProfileField((string)sqlDataReader["PropertyName"]);
					if (!profileField.IsDirty)
					{
						if (propertyByName.CoreProperty.IsMultivalued)
						{
							profileField.AddUnvalidatedValue(obj, setDirty: false);
						}
						else
						{
							profileField.SetUnvalidatedValue(obj, setDirty: false);
						}
						if ((string)sqlDataReader["PropertyName"] == "UserProfile_GUID" && m_Guid == Guid.Empty)
						{
							m_Guid = (Guid)obj;
						}
					}
				}
				return;
			}
			throw new OrganizationNotFoundException(StringResourceManager.GetString("Exception_OrganizationProfileManager_cs02"));
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(963273066u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OrganizationProfile.RetrieveOrganizationProperties() Exception: {0}", ex);
			throw new UserProfileException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_OrganizationProfile_cs03"), new object[1] { sqlCommand.CommandText }));
		}
	}

	private OrganizationProfileValueCollection GetProfileField(string propName)
	{
		Initialize();
		OrganizationProfileValueCollection value = null;
		if (!m_OrganizationProfileFields.TryGetValue(propName, out value))
		{
			value = new OrganizationProfileValueCollection(this, propName);
			m_OrganizationProfileFields.Add(propName, value);
		}
		return value;
	}

	private void RefreshImmediateMembers()
	{
		if (m_bMembersInited)
		{
			return;
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetOrganizationMemberships");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@RecordID", SqlDbType.BigInt).Value = base.RecordId;
		ArrayList arrayList = new ArrayList();
		ArrayList arrayList2 = new ArrayList();
		try
		{
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				UserProfile safeUserProfileWithStatus = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeUserProfileWithStatus(m_userProfileManager, sqlDataReader);
				arrayList.Add(safeUserProfileWithStatus);
				if (sqlDataReader["MembershipType"] != null && ((short)sqlDataReader["MembershipType"] & 2) != 0)
				{
					arrayList2.Add(safeUserProfileWithStatus);
				}
			}
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(963273067u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OrganizationProfile.RefreshImmediateMembers() Exception: {0}", ex);
			throw new UserProfileException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_OrganizationProfile_cs03"), new object[1] { sqlCommand.CommandText }));
		}
		m_userMemberships = (UserProfile[])arrayList.ToArray(typeof(UserProfile));
		m_userLeaders = (UserProfile[])arrayList2.ToArray(typeof(UserProfile));
		m_bMembersInited = true;
	}

	private void RefreshOrganizationalInfo()
	{
		if (m_bOrganizationalInfoInited)
		{
			return;
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetOrganizationalInfo");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@RecordID", SqlDbType.BigInt).Value = base.RecordId;
		ArrayList arrayList = new ArrayList();
		ArrayList arrayList2 = new ArrayList();
		ArrayList arrayList3 = new ArrayList();
		try
		{
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				OrganizationProfile value = new OrganizationProfile(m_objManager, m_userProfileManager, (long)sqlDataReader["RecordID"]);
				arrayList.Add(value);
			}
			sqlDataReader.NextResult();
			while (sqlDataReader.Read())
			{
				OrganizationProfile value2 = new OrganizationProfile(m_objManager, m_userProfileManager, (long)sqlDataReader["RecordID"]);
				arrayList2.Add(value2);
			}
			sqlDataReader.NextResult();
			while (sqlDataReader.Read())
			{
				OrganizationProfile value3 = new OrganizationProfile(m_objManager, m_userProfileManager, (long)sqlDataReader["RecordID"]);
				arrayList3.Add(value3);
			}
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(963273068u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OrganizationProfile.RefreshOrganizationalInfo() Exception: {0}", ex);
			throw new UserProfileException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_OrganizationProfile_cs03"), new object[1] { sqlCommand.CommandText }));
		}
		m_organizationChildren = (OrganizationProfile[])arrayList.ToArray(typeof(OrganizationProfile));
		m_organizationSiblings = (OrganizationProfile[])arrayList2.ToArray(typeof(OrganizationProfile));
		m_organizationAncestors = (OrganizationProfile[])arrayList3.ToArray(typeof(OrganizationProfile));
		m_bOrganizationalInfoInited = true;
	}

	private void UpdateProfile(Microsoft.Office.Server.UserProfiles.OrganizationProfileUpdateWrapper update, bool bBypassCanary)
	{
		if (!bBypassCanary)
		{
			SPUtility.ValidateFormDigest();
		}
		string value = update.GenerateXml();
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_UpdateOrganizationProfileData");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@UpdatePropertyList", SqlDbType.Xml).Value = value;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			Microsoft.Office.Server.UserProfiles.ProfileMasterCache.GetProfileMasterCache(m_objManager.UserProfileApplicationProxy, m_objManager.PartitionID).UpdateSingleNode(this);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(963273069u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OrganizationProfile.UpdateProfile() Exception: {0}", ex);
			throw new UserProfileException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_OrganizationProfile_cs03"), new object[1] { sqlCommand.CommandText }));
		}
	}

	internal string[] GetUsersAccountName(OrganizationMembershipType type)
	{
		ArrayList arrayList = new ArrayList();
		if (m_bMembersInited)
		{
			UserProfile[] users = GetUsers(type);
			UserProfile[] array = users;
			foreach (UserProfile userProfile in array)
			{
				arrayList.Add(userProfile["AccountName"]);
			}
			return (string[])arrayList.ToArray(typeof(string));
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetOrganizationMemberships");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@RecordID", SqlDbType.BigInt).Value = base.RecordId;
		try
		{
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				if (sqlDataReader["MembershipType"] != null && ((OrganizationMembershipType)sqlDataReader["MembershipType"] & type) != 0)
				{
					string value = (string)sqlDataReader["NTName"];
					arrayList.Add(value);
				}
			}
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(963273070u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OrganizationProfile.GetUsersAccountName() Exception: {0}", ex);
			throw new UserProfileException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_OrganizationProfile_cs03"), new object[1] { sqlCommand.CommandText }));
		}
		return (string[])arrayList.ToArray(typeof(string));
	}

	/// <summary>Returns a bitmask of the viewer's rights to see the data of this organization profile.</summary>
	protected internal override int GetViewerRights()
	{
		return 1073741824;
	}

	internal override void RemoveProfile(long importExportId)
	{
		throw new NotSupportedException();
	}

	internal override void BulkPropertiesUpdate(long importExportId, Hashtable properties, string profileId)
	{
		throw new NotSupportedException();
	}

	/// <summary>Gets all the organization profile values for the specified organization property.</summary>
	/// <param name="propName"></param>
	public override ProfileValueCollectionBase GetProfileValueCollection(string propName)
	{
		return this[propName];
	}

	/// <summary>Gets a Boolean value indicating whether the specified user is an owner of this OrganizationProfile.</summary>
	/// <param name="possibleOwner"></param>
	public override bool IsProfileOwner(UserProfile possibleOwner)
	{
		if (possibleOwner == null)
		{
			throw new ArgumentNullException("possibleOwner");
		}
		UserProfile[] leaders = GetLeaders();
		if (leaders != null && possibleOwner != null)
		{
			for (uint num = 0u; num < leaders.Length; num = checked(num + 1))
			{
				if (possibleOwner.Equals(leaders[num]))
				{
					return true;
				}
			}
		}
		return true;
	}

	/// <summary>Gets all changes associated with this OrganizationProfile object.</summary>
	public override UserProfileChangeCollection GetChanges()
	{
		OrganizationProfileChangeQuery changeQuery = new OrganizationProfileChangeQuery();
		return GetChanges(changeQuery);
	}

	/// <summary>Returns changes at a specified location in the change log that have been made to this organization profile and recorded in the change log.</summary>
	/// <param name="changeToken"></param>
	public override UserProfileChangeCollection GetChanges(UserProfileChangeToken changeToken)
	{
		if (changeToken == null)
		{
			throw new ArgumentNullException("changeToken");
		}
		OrganizationProfileChangeQuery organizationProfileChangeQuery = new OrganizationProfileChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true);
		organizationProfileChangeQuery.ChangeTokenStart = changeToken;
		return GetChanges(organizationProfileChangeQuery);
	}

	/// <summary>Returns changes defined by the specified change query that have been made to this organization profile and recorded in the change log.</summary>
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
		return ProfileBase.GetChanges(m_objManager, 0, changeQuery, restrictToColleagueChanges: false, fSortDescending: false, this);
	}

	/// <summary>Commits any changes of property values to the data store. </summary>
	public override void Commit()
	{
		Initialize();
		Microsoft.Office.Server.UserProfiles.OrganizationProfileUpdateWrapper organizationProfileUpdateWrapper = new Microsoft.Office.Server.UserProfiles.OrganizationProfileUpdateWrapper(base.ProfileSubtype.Name, base.RecordId);
		bool flag = false;
		foreach (OrganizationProfileValueCollection value in m_OrganizationProfileFields.Values)
		{
			if (!value.IsDirty)
			{
				continue;
			}
			CoreProperty coreProperty = value.ProfileSubtypeProperty.CoreProperty;
			if (coreProperty != null)
			{
				PropertyDataType propertyDataType = m_objManager.PropertyDataTypes[coreProperty.Type];
				if (propertyDataType.StorageType == PropertyDataType.StorageTypes.Simple && propertyDataType.SqlType != "varbinary")
				{
					organizationProfileUpdateWrapper.AddProperty(value, value.Privacy);
					flag = true;
				}
			}
		}
		if (flag)
		{
			UpdateProfile(organizationProfileUpdateWrapper, bBypassCanary: false);
		}
	}

	/// <summary>Gets all of the immediate members of this organization.</summary>
	public UserProfile[] GetImmediateMembers()
	{
		return GetUsers(OrganizationMembershipType.Member);
	}

	/// <summary>Gets all the leaders of this organization.</summary>
	public UserProfile[] GetLeaders()
	{
		return GetUsers(OrganizationMembershipType.Leader);
	}

	/// <summary>Gets all members of this organization whose membership type matches the specified Microsoft.Office.Server.UserProfiles.OrganizationMembershipType.</summary>
	/// <param name="type"></param>
	public UserProfile[] GetUsers(OrganizationMembershipType type)
	{
		RefreshImmediateMembers();
		return type switch
		{
			OrganizationMembershipType.Member => m_userMemberships, 
			OrganizationMembershipType.Leader => m_userLeaders, 
			_ => null, 
		};
	}

	/// <summary>Adds the specified user profile to this OrganizationProfile object.</summary>
	/// <param name="strAccountName">The name associated with the user profile.</param>
	/// <param name="type">The <see cref="T:Microsoft.Office.Server.UserProfiles.OrganizationMembershipType" /> that identifies the type of membership. The user is either a member or a leader.</param>
	public void AddMember(string strAccountName, OrganizationMembershipType type)
	{
		long recordId = UserProfileManager.GetUserProfile(strAccountName).RecordId;
		AddMember(recordId, type);
	}

	/// <summary>Adds the specified user profile to this OrganizationProfile object.</summary>
	/// <param name="userRecordID">The record identifier for the user profile.</param>
	/// <param name="type">The <see cref="T:Microsoft.Office.Server.UserProfiles.OrganizationMembershipType" /> that identifies the type of membership. The user is either a member or a leader.</param>
	public void AddMember(long userRecordID, OrganizationMembershipType type)
	{
		UserProfile currentUser = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUser(UserProfileManager);
		if (!CheckEditPermission(currentUser))
		{
			throw new UnauthorizedAccessException();
		}
		switch (type)
		{
		case OrganizationMembershipType.Member:
		case OrganizationMembershipType.Leader:
		{
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				string dbSchema;
				SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(dbSchema, "profile_AddUserToOrganization");
				sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
				sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				sqlCommand.Parameters.Add("@RecordID", SqlDbType.BigInt).Value = base.RecordId;
				sqlCommand.Parameters.Add("@OrganizationID", SqlDbType.UniqueIdentifier).Value = ID;
				sqlCommand.Parameters.Add("@UserRecordID", SqlDbType.BigInt).Value = userRecordID;
				sqlCommand.Parameters.Add("@MembershipType", SqlDbType.SmallInt).Value = type;
				try
				{
					profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
				}
				catch (SqlException ex)
				{
					ULS.SendTraceTag(963273072u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OrganizationProfile.AddMember() Exception: {0}", ex);
					throw new UserProfileException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_OrganizationProfile_cs03"), new object[1] { sqlCommand.CommandText }));
				}
			}
			m_bMembersInited = false;
			break;
		}
		default:
			throw new ArgumentException(StringResourceManager.GetString("Exception_OrganizationProfile_cs02"), "OrganizationMembershipType");
		}
	}

	/// <summary>Removes the specified user from the membership of this OrganizationProfile object.</summary>
	/// <param name="strAccountName">The account name of the user to be removed.</param>
	public void RemoveMember(string strAccountName)
	{
		long recordId = UserProfileManager.GetUserProfile(strAccountName).RecordId;
		RemoveMember(recordId);
	}

	/// <summary>Removes the specified user from the membership of this OrganizationProfile object.</summary>
	/// <param name="userRecordID">The record identifier associated with the user to be removed.</param>
	public void RemoveMember(long userRecordID)
	{
		UserProfile currentUser = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUser(UserProfileManager);
		if (!CheckEditPermission(currentUser))
		{
			throw new UnauthorizedAccessException();
		}
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_RemoveUserFromOrganization");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@RecordID", SqlDbType.BigInt).Value = base.RecordId;
			sqlCommand.Parameters.Add("@OrganizationID", SqlDbType.UniqueIdentifier).Value = ID;
			sqlCommand.Parameters.Add("@UserRecordID", SqlDbType.BigInt).Value = userRecordID;
			try
			{
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(963273073u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OrganizationProfile.RemoveMember() Exception: {0}", ex);
				throw new UserProfileException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_OrganizationProfile_cs03"), new object[1] { sqlCommand.CommandText }));
			}
		}
		m_bMembersInited = false;
	}

	/// <summary>Gets every OrganizationProfile object that is a child of this OrganizationProfile.</summary>
	public OrganizationProfile[] GetChildren()
	{
		RefreshOrganizationalInfo();
		return m_organizationChildren;
	}

	/// <summary>Gets ever sibling OrganizationProfile object of this OrganizationProfile.</summary>
	public OrganizationProfile[] GetSiblings()
	{
		RefreshOrganizationalInfo();
		return m_organizationSiblings;
	}

	/// <summary>Gets every OrganizationProfile object in the management chain of this OrganizationProfile.</summary>
	/// <returns>
	///   <see cref="T:Microsoft.Office.Server.UserProfiles.OrganizationProfile" />
	/// .</returns>
	public OrganizationProfile[] GetAncestors()
	{
		RefreshOrganizationalInfo();
		return m_organizationAncestors;
	}
}
