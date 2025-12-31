using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Xml;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles.Cache;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Provides methods and properties to add, delete, retrieve, set, and manage a member group.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class MemberGroup : ProfileBase, IEnumerable
{
	private struct StagedMember
	{
		public long RecordId { get; set; }

		public bool IsGroup { get; set; }

		public bool IsDelete { get; set; }
	}

	private enum StatusFlags
	{
		isGroup = 1,
		isDelete = 2,
		isExistingMember = 2,
		isStagedMember = 4,
		isPendingMember = 8
	}

	internal sealed class MembershipEnumerator : IEnumerator
	{
		private const int m_nPageSize = 10;

		private MemberGroup m_MemberGroup;

		private UserProfileManager m_UserProfileManager;

		private Queue m_MemberQueue;

		private bool m_bMoreItemsExist;

		private long m_nLastRecordId;

		private string m_LastSortColumnValue;

		private long m_CurrentUserRecordId = -1L;

		private MembershipSortColumn m_SortBy = MembershipSortColumn.PreferredName;

		private MembershipSortDirection m_SortDirection;

		private object upCurrent;

		public MembershipSortColumn SortBy
		{
			get
			{
				return m_SortBy;
			}
			set
			{
				m_SortBy = value;
				Reset();
			}
		}

		public MembershipSortDirection SortDirection
		{
			get
			{
				return m_SortDirection;
			}
			set
			{
				m_SortDirection = value;
				Reset();
			}
		}

		public string LastSortColumnValue
		{
			get
			{
				return m_LastSortColumnValue;
			}
			set
			{
				m_LastSortColumnValue = value;
			}
		}

		public long LastRecordID
		{
			get
			{
				return m_nLastRecordId;
			}
			set
			{
				m_nLastRecordId = value;
			}
		}

		public object Current => upCurrent;

		public bool HasMoreData()
		{
			return m_bMoreItemsExist;
		}

		public MembershipEnumerator(MemberGroup memberGroup, UserProfileManager profileManager)
		{
			m_MemberGroup = memberGroup;
			m_UserProfileManager = profileManager;
			m_MemberQueue = new Queue();
			Reset();
		}

		public bool MoveNext()
		{
			if (m_CurrentUserRecordId < 0)
			{
				return false;
			}
			if (m_MemberQueue.Count == 0 && m_bMoreItemsExist)
			{
				PopulateQueue();
			}
			if (m_MemberQueue.Count > 0)
			{
				upCurrent = m_MemberQueue.Dequeue();
				return true;
			}
			return false;
		}

		public void Reset()
		{
			m_MemberQueue.Clear();
			m_nLastRecordId = 0L;
			m_bMoreItemsExist = true;
			m_LastSortColumnValue = null;
			UserProfile userProfile = null;
			try
			{
				userProfile = m_UserProfileManager.GetUserProfile(bCreateIfNotExist: true);
			}
			catch (UnauthorizedAccessException)
			{
				m_CurrentUserRecordId = -1L;
				return;
			}
			catch (UserExistsException)
			{
				userProfile = m_UserProfileManager.GetUserProfile(bCreateIfNotExist: false);
			}
			m_CurrentUserRecordId = userProfile.RecordId;
		}

		private void PopulateQueue()
		{
			m_bMoreItemsExist = false;
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_MemberGroup.PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "membership_getGroupMembershipsPaged");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_MemberGroup.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@Id", SqlDbType.BigInt).Value = m_MemberGroup.Id;
			sqlCommand.Parameters.Add("@ViewerRecordId", SqlDbType.BigInt).Value = m_CurrentUserRecordId;
			sqlCommand.Parameters.Add("@Count", SqlDbType.Int).Value = 11;
			sqlCommand.Parameters.Add("@SortPropertyId", SqlDbType.BigInt).Value = (long)SortBy;
			sqlCommand.Parameters.Add("@SortDirection", SqlDbType.Bit).Value = SortDirection == MembershipSortDirection.DSC;
			sqlCommand.Parameters.Add("@ItemBeforeFirst", SqlDbType.NVarChar).Value = ((m_LastSortColumnValue == null) ? string.Empty : m_LastSortColumnValue);
			sqlCommand.Parameters.Add("@RecordIdBeforeFirst", SqlDbType.BigInt).Value = m_nLastRecordId;
			sqlCommand.Parameters.Add("@Collation", SqlDbType.NVarChar, 60).Value = DBNull.Value;
			try
			{
				int num = 0;
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				while (sqlDataReader.Read())
				{
					Guid guid = (Guid)sqlDataReader["UserID"];
					string safeString = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlDataReader["NTName"]);
					string safeString2 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlDataReader["PreferredName"]);
					string safeString3 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlDataReader["Email"]);
					string safeString4 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlDataReader["SipAddress"]);
					int profileSubtypeId = (int)sqlDataReader["ProfileSubtypeID"];
					string safeString5 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlDataReader["Title"]);
					string safeString6 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlDataReader["Department"]);
					string strAboutMe = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlDataReader["AboutMe"]);
					long num2 = (long)sqlDataReader["RecordId"];
					string strPictureURL = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlDataReader["PictureURL"]);
					bool flag = Convert.ToBoolean(sqlDataReader["IsAboutMeVisible"], CultureInfo.InvariantCulture);
					bool flag2 = Convert.ToBoolean(sqlDataReader["IsPictureURLVisible"], CultureInfo.InvariantCulture);
					if (!flag)
					{
						strAboutMe = null;
					}
					if (!flag2)
					{
						strPictureURL = null;
					}
					if (num < 10)
					{
						UserProfile ownerProfile = new UserProfile(m_UserProfileManager, safeString, safeString2, safeString3, safeString4, guid, num2, profileSubtypeId, safeString5, safeString6, strAboutMe, strPictureURL);
						Membership obj = new Membership(ownerProfile, sqlDataReader);
						m_MemberQueue.Enqueue(obj);
						m_nLastRecordId = num2;
						if (SortBy == MembershipSortColumn.Department)
						{
							m_LastSortColumnValue = safeString6;
						}
						else if (SortBy == MembershipSortColumn.Title)
						{
							m_LastSortColumnValue = safeString5;
						}
						else
						{
							m_LastSortColumnValue = safeString2;
						}
					}
					else if (num == 10)
					{
						m_bMoreItemsExist = true;
					}
					num = checked(num + 1);
				}
			}
			catch (SqlException e)
			{
				throw new MembershipException(StringResourceManager.GetString("Exception_MemberGroup_cs13"), e);
			}
		}
	}

	internal const byte DL_TYPE_DEFAULT = 0;

	internal const byte SG_NO_MAILID = 1;

	private string m_strDisplayName;

	private string m_strMailNickName;

	private string m_strDescription;

	private string m_strUrl;

	private string m_strSourceReference;

	private long m_DSGroupType;

	private string m_DataSource;

	private bool? m_userCreated;

	private MemberGroupManager m_objManager;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal long m_nMemberCount;

	private Guid m_sourceId = Guid.Empty;

	private DateTime m_LastUpdate;

	private UserProfileManager m_UserProfileManager;

	internal static readonly Microsoft.Office.Server.UserProfiles.GroupPropertyDefinition[] groupPropertyDefinitions = new Microsoft.Office.Server.UserProfiles.GroupPropertyDefinition[9]
	{
		new Microsoft.Office.Server.UserProfiles.GroupPropertyDefinition(0L, "SourceReference", "urn:schemas-microsoft-com:sharepoint:portal:profile:SourceReference", 6, "string (Single Value)", null, 2048, 0, isSection: false, isMultiValued: false, isAlias: false, isAuxiliary: false, isUpgrade: false, isUpgradePrivate: false, isSearchable: false, 0, isExpand: false, isEventLog: false, isSystem: false, isVisible: false, isVisibleOnViewer: false, isReplicable: false, 0, isEditable: false, isAdminEditOnly: false, isImport: false, donotUseTaxonomy: false),
		new Microsoft.Office.Server.UserProfiles.GroupPropertyDefinition(1L, "MailNickName", "urn:schemas-microsoft-com:sharepoint:portal:profile:MailNickName", 6, "string (Single Value)", null, 250, 0, isSection: false, isMultiValued: false, isAlias: false, isAuxiliary: false, isUpgrade: false, isUpgradePrivate: false, isSearchable: false, 0, isExpand: false, isEventLog: false, isSystem: false, isVisible: false, isVisibleOnViewer: false, isReplicable: false, 0, isEditable: false, isAdminEditOnly: false, isImport: false, donotUseTaxonomy: false),
		new Microsoft.Office.Server.UserProfiles.GroupPropertyDefinition(2L, "SID", "urn:schemas-microsoft-com:sharepoint:portal:profile:SID", 7, "binary", null, 512, 1, isSection: false, isMultiValued: false, isAlias: false, isAuxiliary: false, isUpgrade: false, isUpgradePrivate: false, isSearchable: false, 0, isExpand: false, isEventLog: false, isSystem: false, isVisible: false, isVisibleOnViewer: false, isReplicable: false, 0, isEditable: false, isAdminEditOnly: false, isImport: false, donotUseTaxonomy: false),
		new Microsoft.Office.Server.UserProfiles.GroupPropertyDefinition(3L, "Description", "urn:schemas-microsoft-com:sharepoint:portal:profile:Description", 6, "string (Single Value)", null, 1500, 0, isSection: false, isMultiValued: false, isAlias: false, isAuxiliary: false, isUpgrade: false, isUpgradePrivate: false, isSearchable: false, 0, isExpand: false, isEventLog: false, isSystem: false, isVisible: false, isVisibleOnViewer: false, isReplicable: false, 0, isEditable: false, isAdminEditOnly: false, isImport: false, donotUseTaxonomy: false),
		new Microsoft.Office.Server.UserProfiles.GroupPropertyDefinition(4L, "Url", "urn:schemas-microsoft-com:sharepoint:portal:profile:Url", 10, "URL", null, 2048, 0, isSection: false, isMultiValued: false, isAlias: false, isAuxiliary: false, isUpgrade: false, isUpgradePrivate: false, isSearchable: false, 0, isExpand: false, isEventLog: false, isSystem: false, isVisible: false, isVisibleOnViewer: false, isReplicable: false, 0, isEditable: false, isAdminEditOnly: false, isImport: false, donotUseTaxonomy: false),
		new Microsoft.Office.Server.UserProfiles.GroupPropertyDefinition(5L, "Member", "urn:schemas-microsoft-com:sharepoint:portal:profile:Member", 16, "string (Multi Value)", null, 0, 0, isSection: false, isMultiValued: true, isAlias: false, isAuxiliary: false, isUpgrade: false, isUpgradePrivate: false, isSearchable: false, 0, isExpand: false, isEventLog: false, isSystem: false, isVisible: false, isVisibleOnViewer: false, isReplicable: false, 0, isEditable: false, isAdminEditOnly: false, isImport: false, donotUseTaxonomy: true),
		new Microsoft.Office.Server.UserProfiles.GroupPropertyDefinition(6L, "GroupType", "urn:schemas-microsoft-com:sharepoint:portal:profile:GroupType", 2, "big integer", null, 0, 0, isSection: false, isMultiValued: false, isAlias: false, isAuxiliary: false, isUpgrade: false, isUpgradePrivate: false, isSearchable: false, 0, isExpand: false, isEventLog: false, isSystem: false, isVisible: false, isVisibleOnViewer: false, isReplicable: false, 0, isEditable: false, isAdminEditOnly: false, isImport: false, donotUseTaxonomy: false),
		new Microsoft.Office.Server.UserProfiles.GroupPropertyDefinition(7L, "PreferredName", "urn:schemas-microsoft-com:sharepoint:portal:profile:PreferredName", 6, "string (Single Value)", null, 256, 0, isSection: false, isMultiValued: false, isAlias: true, isAuxiliary: false, isUpgrade: false, isUpgradePrivate: false, isSearchable: false, 0, isExpand: false, isEventLog: false, isSystem: false, isVisible: false, isVisibleOnViewer: false, isReplicable: false, 0, isEditable: false, isAdminEditOnly: false, isImport: false, donotUseTaxonomy: false),
		new Microsoft.Office.Server.UserProfiles.GroupPropertyDefinition(8L, "domain", "urn:schemas-microsoft-com:sharepoint:portal:profile:DataSource", 6, "string (Single Value)", null, 400, 0, isSection: false, isMultiValued: false, isAlias: false, isAuxiliary: false, isUpgrade: false, isUpgradePrivate: false, isSearchable: false, 0, isExpand: false, isEventLog: false, isSystem: false, isVisible: false, isVisibleOnViewer: false, isReplicable: false, 0, isEditable: false, isAdminEditOnly: false, isImport: false, donotUseTaxonomy: false)
	};

	internal long GroupType
	{
		get
		{
			return m_DSGroupType;
		}
		set
		{
			m_DSGroupType = value;
		}
	}

	internal string DataSource => m_DataSource;

	internal sealed override Guid PartitionID => m_UserProfileManager.PartitionID;

	/// <summary>Gets or sets the display name of the member group.</summary>
	/// <returns>The display name of the member group.</returns>
	public override string DisplayName
	{
		get
		{
			return m_strDisplayName;
		}
		set
		{
			if (!m_UserProfileManager.IsProfileAdmin)
			{
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_MemberGroup_cs3"));
			}
			m_strDisplayName = Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidatedString(value, 250, isRequired: true);
		}
	}

	/// <summary>Gets or sets the mailing nick name of the member group.</summary>
	/// <returns>The mailing nick name.</returns>
	public string MailNickName
	{
		get
		{
			if (string.IsNullOrEmpty(m_strMailNickName))
			{
				return "(null)";
			}
			return m_strMailNickName;
		}
		set
		{
			if (!m_UserProfileManager.IsProfileAdmin)
			{
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_MemberGroup_cs3"));
			}
			m_strMailNickName = Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidatedString(value, 250, isRequired: false);
		}
	}

	/// <summary>Gets or sets the description of a member group.</summary>
	/// <returns>The description of a member group.</returns>
	public string Description
	{
		get
		{
			return m_strDescription;
		}
		set
		{
			if (!m_UserProfileManager.IsProfileAdmin)
			{
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_MemberGroup_cs3"));
			}
			m_strDescription = Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidatedString(value, 1500, isRequired: false);
		}
	}

	/// <summary>Gets or sets the URL of the member group.</summary>
	/// <returns>The URL of the member group.</returns>
	public string Url
	{
		get
		{
			if (string.IsNullOrEmpty(m_strUrl))
			{
				return Microsoft.Office.Server.UserProfiles.MembershipGlobal.GetUrlFromMail(m_strMailNickName);
			}
			return m_strUrl;
		}
		set
		{
			if (!m_UserProfileManager.IsProfileAdmin)
			{
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_MemberGroup_cs3"));
			}
			if (string.IsNullOrEmpty(value))
			{
				m_strUrl = null;
			}
			else
			{
				m_strUrl = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ValidatedUrl(Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidatedString(value, 2048, isRequired: true));
			}
		}
	}

	/// <summary>Gets or sets the membership source unique reference for the member group.</summary>
	/// <returns>The source unique reference for a member group.</returns>
	public string SourceReference
	{
		get
		{
			return m_strSourceReference;
		}
		set
		{
			if (!m_UserProfileManager.IsProfileAdmin)
			{
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_MemberGroup_cs3"));
			}
			m_strSourceReference = Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidatedString(value, 2048, isRequired: true);
		}
	}

	internal bool IsSecurityGroup => (m_DSGroupType & 0x80000000u) != 0;

	internal bool IsDistributionList => !IsSecurityGroup;

	/// <summary>Gets or sets the internal unique identifier.</summary>
	/// <returns>The internal unique identifier.</returns>
	public Guid SourceInternal => m_sourceId;

	/// <summary>Gets the membership source for the member group.</summary>
	/// <returns>The membership source.</returns>
	public MembershipSource Source
	{
		get
		{
			Guid sourceInternal = SourceInternal;
			if (sourceInternal == PrivacyPolicyIdConstants.MembershipsFromDistributionLists)
			{
				return MembershipSource.DistributionList;
			}
			if (sourceInternal == PrivacyPolicyIdConstants.MembershipsFromSharePointSites)
			{
				return MembershipSource.SharePointSite;
			}
			return MembershipSource.Other;
		}
	}

	/// <summary>Gets the number of members in a member group.</summary>
	/// <returns>The number of members in a member group.</returns>
	public long Count => m_nMemberCount;

	/// <summary>Gets the ID of the member group.</summary>
	/// <returns>The ID of the member group.</returns>
	public long Id => m_RecordId;

	/// <summary>Gets the DateTime value of when the member group was last updated.</summary>
	/// <returns>The DateTime value.</returns>
	public DateTime LastUpdate => m_LastUpdate;

	public override Uri PublicUrl
	{
		get
		{
			string text = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(Url);
			if (!string.IsNullOrEmpty(text))
			{
				return new Uri(text);
			}
			return null;
		}
	}

	public override ProfileBase Parent
	{
		get
		{
			throw new NotImplementedException();
		}
		set
		{
			throw new NotImplementedException();
		}
	}

	public override ProfileManagerBase ProfileManagerBase => m_objManager;

	public override ProfileType ProfileType => ProfileType.Group;

	internal override UserProfileManager UserProfileManager => m_UserProfileManager;

	internal MemberGroup(UserProfileManager profileManager)
	{
		m_RecordId = long.MinValue;
		m_UserProfileManager = profileManager;
		m_sourceId = PrivacyPolicyIdConstants.MembershipsFromDistributionLists;
		MailNickName = "(null)";
		Description = string.Empty;
	}

	internal MemberGroup(UserProfileManager profileManager, Guid source, long groupType, string displayName, string MailNickName, string description, string url, string sourceReference, byte[] sid, bool userCreated, string dataSource)
	{
		m_RecordId = long.MinValue;
		m_UserProfileManager = profileManager;
		m_sourceId = source;
		DisplayName = displayName;
		this.MailNickName = MailNickName;
		Description = description;
		Url = url;
		SourceReference = sourceReference;
		m_bSID = sid;
		m_userCreated = userCreated;
		m_DSGroupType = groupType;
		m_DataSource = dataSource;
		Commit();
	}

	internal MemberGroup(UserProfileManager profileManager, Guid source, string sourceReference)
	{
		m_RecordId = long.MinValue;
		m_UserProfileManager = profileManager;
		Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateArgument("sourceReference", sourceReference);
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "membership_getGroupBySourceAndSourceReference");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@Source", SqlDbType.UniqueIdentifier).Value = source;
		sqlCommand.Parameters.Add("@SourceReference", SqlDbType.NVarChar, 2048).Value = sourceReference;
		ExecuteGetOneGroup(sqlCommand, profileDatabaseSqlSession);
	}

	internal MemberGroup(UserProfileManager profileManager, long id)
	{
		m_RecordId = id;
		m_UserProfileManager = profileManager;
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "membership_getGroupById");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@Id", SqlDbType.BigInt).Value = id;
		ExecuteGetOneGroup(sqlCommand, profileDatabaseSqlSession);
	}

	internal MemberGroup(MemberGroupManager groupManager, UserProfileManager userManager, long id)
		: this(userManager, id)
	{
		m_objManager = groupManager;
	}

	internal MemberGroup(UserProfileManager profileManager, SqlDataReader dataReader, bool useGenericColumnNames)
	{
		m_RecordId = long.MinValue;
		m_UserProfileManager = profileManager;
		SetValuesFromDataReader(dataReader, useGenericColumnNames);
	}

	internal MemberGroup(UserProfileManager profileManager, Microsoft.Office.Server.UserProfiles.Cache.MemberGroupData memberGroupData)
	{
		m_RecordId = long.MinValue;
		m_UserProfileManager = profileManager;
		SetValuesFromMemberGroupData(memberGroupData);
	}

	private void ExecuteGetOneGroup(SqlCommand sqlCmd, SqlSession sqlSession)
	{
		try
		{
			using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sqlCmd);
			if (!sqlDataReader.Read())
			{
				throw new MemberGroupNotFoundException(StringResourceManager.GetString("Exception_MemberGroup_cs0"));
			}
			SetValuesFromDataReader(sqlDataReader, useGenericColumnNames: true);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1869375085u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error retrieving MemberGroup from database: {0}.", ex);
			throw new MembershipException(StringResourceManager.GetString("Exception_MemberGroup_cs1"));
		}
	}

	private void SetValuesFromDataReader(SqlDataReader sqlRecords, bool useGenericColumnNames)
	{
		try
		{
			m_LastUpdate = (DateTime)sqlRecords["LastUpdate"];
			m_RecordId = (long)sqlRecords[useGenericColumnNames ? "Id" : "MemberGroupId"];
			m_nMemberCount = (long)sqlRecords["MemberCount"];
			m_sourceId = (Guid)sqlRecords["Source"];
			int num = -1;
			try
			{
				num = sqlRecords.GetOrdinal("SID");
			}
			catch (IndexOutOfRangeException)
			{
			}
			if (num >= 0 && !sqlRecords.IsDBNull(num))
			{
				m_bSID = (byte[])sqlRecords.GetValue(num);
			}
			m_strUrl = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlRecords["Url"]);
			m_strSourceReference = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlRecords["SourceReference"]);
			m_strDisplayName = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlRecords["DisplayName"]);
			m_strMailNickName = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlRecords["MailNickName"]);
			m_strDescription = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlRecords["Description"]);
			if (!string.IsNullOrEmpty(m_strUrl) && m_strUrl.StartsWith("http", StringComparison.OrdinalIgnoreCase))
			{
				try
				{
					m_strUrl = SPFarm.Local.AlternateUrlCollections.RebaseUriWithAlternateUri(new Uri(m_strUrl), ServerApplication.CurrentUrlZone).OriginalString;
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(1869375086u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MemberGroup.SetValuesFromDataReader: Error canonicalizing Url ('{0}'): {1}.", m_strUrl, ex2);
				}
			}
			if (!Convert.IsDBNull(sqlRecords["DSGroupType"]))
			{
				m_DSGroupType = (long)Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeObject(sqlRecords["DSGroupType"]);
			}
			if (!Convert.IsDBNull(sqlRecords["DataSource"]))
			{
				m_DataSource = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlRecords["DataSource"]);
			}
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(1869375087u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error setting MemberGroup values retrieved from the database: {0}.", ex3);
			throw new MembershipException(StringResourceManager.GetString("Exception_MemberGroup_cs2"), ex3);
		}
	}

	private void SetValuesFromMemberGroupData(Microsoft.Office.Server.UserProfiles.Cache.MemberGroupData memberGroupData)
	{
		try
		{
			m_LastUpdate = memberGroupData.LastUpdate;
			m_RecordId = memberGroupData.ID;
			m_nMemberCount = memberGroupData.MemberCount;
			m_sourceId = memberGroupData.Source;
			m_strUrl = memberGroupData.Url;
			m_strSourceReference = memberGroupData.SourceReference;
			m_strDisplayName = memberGroupData.DisplayName;
			m_strMailNickName = memberGroupData.MailNickName;
			m_strDescription = memberGroupData.Description;
			if (!string.IsNullOrEmpty(m_strUrl) && m_strUrl.StartsWith("http", StringComparison.OrdinalIgnoreCase))
			{
				try
				{
					m_strUrl = SPFarm.Local.AlternateUrlCollections.RebaseUriWithAlternateUri(new Uri(m_strUrl), ServerApplication.CurrentUrlZone).OriginalString;
				}
				catch (UriFormatException ex)
				{
					ULS.SendTraceTag(1681221175u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MemberGroup.SetValuesFromDataReader: Error canonicalizing Url ('{0}'): {1}.", m_strUrl, ex);
				}
			}
			if (memberGroupData.SID != null && memberGroupData.SID.Length > 0)
			{
				m_bSID = memberGroupData.SID;
			}
			m_DSGroupType = memberGroupData.DSGroupType;
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1681221176u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error setting MemberGroup values retrieved from the cache: {0}.", ex2);
			throw new MembershipException(StringResourceManager.GetString("Exception_MemberGroup_cs2"), ex2);
		}
	}

	/// <summary>Deletes the member group.</summary>
	public void Delete()
	{
		if (!m_UserProfileManager.IsProfileAdmin)
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_MemberGroup_cs4"));
		}
		SPUtility.ValidateFormDigest();
		using SqlCommand sqlCommand = new SqlCommand();
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@Id", SqlDbType.BigInt).Value = m_RecordId;
		sqlCommand.Parameters.Add("@SourceId", SqlDbType.UniqueIdentifier).Value = m_sourceId;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		try
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.SetCommandText(dbSchema, "membership_deleteGroup");
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1869375089u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error deleting MemberGroup '{0}': {1}.", m_RecordId.ToString(CultureInfo.InvariantCulture), ex);
			throw new MembershipException(StringResourceManager.GetString("Exception_MemberGroup_cs5"));
		}
	}

	/// <summary>Commits changes made to the member group.</summary>
	public override void Commit()
	{
		if (!m_UserProfileManager.IsProfileAdmin)
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_MemberGroup_cs6"));
		}
		SPUtility.ValidateFormDigest();
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "membership_updateGroup");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		if (m_RecordId != long.MinValue)
		{
			sqlCommand.Parameters.Add("@Id", SqlDbType.BigInt).Value = m_RecordId;
		}
		sqlCommand.Parameters.Add("@Source", SqlDbType.UniqueIdentifier).Value = m_sourceId;
		sqlCommand.Parameters.Add("@DisplayName", SqlDbType.NVarChar, 250).Value = m_strDisplayName;
		sqlCommand.Parameters.Add("@MailNickName", SqlDbType.NVarChar, 250).Value = m_strMailNickName;
		sqlCommand.Parameters.Add("@Description", SqlDbType.NVarChar, 1500).Value = m_strDescription;
		sqlCommand.Parameters.Add("@Url", SqlDbType.NVarChar, 2048).Value = m_strUrl;
		sqlCommand.Parameters.Add("@SourceReference", SqlDbType.NVarChar, 2048).Value = m_strSourceReference;
		sqlCommand.Parameters.Add("@DSGroupType", SqlDbType.BigInt).Value = m_DSGroupType;
		if (!string.IsNullOrEmpty(m_DataSource))
		{
			sqlCommand.Parameters.Add("@DataSource", SqlDbType.NVarChar, 400).Value = m_DataSource;
		}
		if (m_bSID != null)
		{
			sqlCommand.Parameters.Add("@SID", SqlDbType.VarBinary, 512).Value = m_bSID;
		}
		sqlCommand.Parameters.Add("@UserCreated", SqlDbType.Bit).Value = m_userCreated;
		if ((m_DSGroupType & 0x80000000u) != 0)
		{
			sqlCommand.Parameters.Add("@Type", SqlDbType.TinyInt).Value = (byte)1;
		}
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("ReturnValue", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.ReturnValue;
		SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@LastUpdate", SqlDbType.DateTime);
		sqlParameter2.Direction = ParameterDirection.Output;
		SqlParameter sqlParameter3 = sqlCommand.Parameters.Add("@NewId", SqlDbType.BigInt);
		sqlParameter3.Direction = ParameterDirection.Output;
		SqlParameter sqlParameter4 = sqlCommand.Parameters.Add("@Error", SqlDbType.Int);
		sqlParameter4.Direction = ParameterDirection.Output;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1869375091u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error saving MemberGroup '{0}': {1}.", m_RecordId.ToString(CultureInfo.InvariantCulture), ex);
			throw new MembershipException(StringResourceManager.GetString("Exception_MemberGroup_cs8"));
		}
		if ((int)sqlParameter4.Value != 0)
		{
			ULS.SendTraceTag(1869375090u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error saving MemberGroup '{0}': SQL error return code of {1}.", m_RecordId.ToString(CultureInfo.InvariantCulture), sqlParameter4.Value.ToString());
			throw new MembershipException(StringResourceManager.GetString("Exception_MemberGroup_cs7"));
		}
		if (sqlParameter.Value != DBNull.Value && sqlParameter.Value != null)
		{
			switch ((int)sqlParameter.Value)
			{
			case -1:
				throw new MemberGroupExistsException(StringResourceManager.GetString("Exception_MemberGroup_cs9"));
			case -2:
				throw new MemberGroupNotFoundException(StringResourceManager.GetString("Exception_MemberGroup_cs10"));
			}
		}
		m_LastUpdate = (DateTime)sqlParameter2.Value;
		if (m_RecordId == long.MinValue)
		{
			m_RecordId = (long)sqlParameter3.Value;
		}
	}

	/// <summary>Gets the number of members in a particular member group.</summary>
	/// <returns>An array of members in a particular member group.</returns>
	public Membership[] GetAllMemberships()
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "membership_getGroupMemberships");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@Id", SqlDbType.BigInt).Value = m_RecordId;
		try
		{
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			ArrayList arrayList = new ArrayList();
			while (sqlDataReader.Read())
			{
				UserProfile safeUserProfile = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeUserProfile(m_UserProfileManager, sqlDataReader, hasTitle: false, null);
				Membership value = new Membership(safeUserProfile, sqlDataReader);
				arrayList.Add(value);
			}
			return (Membership[])arrayList.ToArray(typeof(Membership));
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1869375092u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error retrieving all memberships from MemberGroup '{0}': {1}.", m_RecordId.ToString(CultureInfo.InvariantCulture), ex);
			throw new MembershipException(StringResourceManager.GetString("Exception_MemberGroup_cs11"));
		}
	}

	public string[] GetGroupMembers()
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "ImportExport_GetGroupMembers");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@Id", SqlDbType.BigInt).Value = m_RecordId;
		try
		{
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			List<string> list = new List<string>();
			while (sqlDataReader.Read())
			{
				list.Add(Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlDataReader["DistinguishedName"]));
			}
			return list.ToArray();
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1680895033u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error retrieving members of MemberGroup '{0}': {1}.", m_RecordId.ToString(CultureInfo.InvariantCulture), ex);
			throw new MembershipException(StringResourceManager.GetString("Exception_MemberGroup_cs11"));
		}
	}

	public Membership[] GetImmediateMemberships()
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "membership_getGroupImmediateMemberships");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@Id", SqlDbType.BigInt).Value = m_RecordId;
		try
		{
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			ArrayList arrayList = new ArrayList();
			while (sqlDataReader.Read())
			{
				UserProfile userProfile = m_UserProfileManager.GetUserProfile((long)sqlDataReader["RecordId"]);
				Membership value = new Membership(userProfile, sqlDataReader);
				arrayList.Add(value);
			}
			return (Membership[])arrayList.ToArray(typeof(Membership));
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(963010869u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error retrieving immediate memberships from MemberGroup '{0}': {1}.", m_RecordId.ToString(CultureInfo.InvariantCulture), ex);
			throw new MembershipException(StringResourceManager.GetString("Exception_MemberGroup_cs11"));
		}
	}

	/// <summary>Returns an enumerator that can iterate through the <see cref="T:Microsoft.Office.Server.UserProfiles.MemberGroup" /> instance.</summary>
	/// <returns>An IEnumerator interface used to iterate the <see cref="T:Microsoft.Office.Server.UserProfiles.MemberGroup" /> object.</returns>
	public IEnumerator GetEnumerator()
	{
		return new MembershipEnumerator(this, m_UserProfileManager);
	}

	internal MemberGroup[] GetRelatedGroups()
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "membership_getRelatedGroups");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@Id", SqlDbType.BigInt).Value = m_RecordId;
		try
		{
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			ArrayList arrayList = new ArrayList();
			while (sqlDataReader.Read())
			{
				MemberGroup value = new MemberGroup(m_UserProfileManager, sqlDataReader, useGenericColumnNames: true);
				arrayList.Add(value);
			}
			return (MemberGroup[])arrayList.ToArray(typeof(MemberGroup));
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1869375093u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error retrieving all related groups from MemberGroup '{0}': {1}.", m_RecordId.ToString(CultureInfo.InvariantCulture), ex);
			throw new MembershipException(StringResourceManager.GetString("Exception_MemberGroup_cs12"));
		}
	}

	internal void UpdateGroupMember(long importExportId, List<object> members)
	{
		StringBuilder stringBuilder = new StringBuilder();
		XmlWriterSettings xmlWriterSettings = new XmlWriterSettings();
		xmlWriterSettings.OmitXmlDeclaration = true;
		xmlWriterSettings.ConformanceLevel = ConformanceLevel.Fragment;
		int num = 0;
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		using XmlWriter xmlWriter = XmlWriter.Create(stringBuilder, xmlWriterSettings);
		xmlWriter.WriteStartElement("Ms");
		using SqlCommand sqlCommand = new SqlCommand();
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@importExportId", SqlDbType.BigInt).Value = importExportId;
		sqlCommand.Parameters.Add("@parentGroupId", SqlDbType.BigInt).Value = Id;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@members", SqlDbType.NVarChar);
		sqlCommand.SetCommandText(dbSchema, "ImportExport_ImportMembers");
		if (members != null)
		{
			foreach (object member in members)
			{
				xmlWriter.WriteStartElement("M");
				xmlWriter.WriteAttributeString("DN", member.ToString());
				xmlWriter.WriteEndElement();
				num = checked(num + 1);
				if (num == 1000)
				{
					xmlWriter.WriteEndElement();
					xmlWriter.Flush();
					sqlParameter.Value = stringBuilder.ToString();
					profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
					stringBuilder.Clear();
					xmlWriter.WriteStartElement("Ms");
					num = 0;
				}
			}
		}
		if (num > 0 || members == null || members.Count == 0)
		{
			xmlWriter.WriteEndElement();
			xmlWriter.Flush();
			sqlParameter.Value = stringBuilder.ToString();
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
	}

	private void MergeMembersWithDNMapping(long recordId, int status, string DN, Dictionary<string, int> map, List<StagedMember> stagedList, List<string> pendingDeleteList, Dictionary<long, int> stagedForDeletion)
	{
		int value = 0;
		if ((status & 8) != 0)
		{
			if (!map.TryGetValue(DN, out value))
			{
				pendingDeleteList.Add(DN);
			}
			else
			{
				map[DN] = value | 8;
			}
		}
		else if ((status & 4) != 0)
		{
			if (DN == null || !map.TryGetValue(DN, out value))
			{
				if ((status & 2) == 0)
				{
					stagedList.Add(new StagedMember
					{
						RecordId = recordId,
						IsGroup = ((status & 1) != 0),
						IsDelete = true
					});
					stagedForDeletion[recordId] |= 1 << (status & 1);
				}
			}
			else if ((status & 2) != 0)
			{
				stagedList.Add(new StagedMember
				{
					RecordId = recordId,
					IsGroup = ((status & 1) != 0),
					IsDelete = false
				});
			}
			else
			{
				if ((value & 8) != 0)
				{
					pendingDeleteList.Add(DN);
				}
				map[DN] = value | 4;
			}
		}
		else if (DN == null || !map.TryGetValue(DN, out value))
		{
			if (!stagedForDeletion.TryGetValue(recordId, out var value2) || (value2 & (1 << (status & 1))) == 0)
			{
				stagedList.Add(new StagedMember
				{
					RecordId = recordId,
					IsGroup = ((status & 1) != 0),
					IsDelete = true
				});
			}
		}
		else
		{
			if ((value & 8) != 0)
			{
				pendingDeleteList.Add(DN);
			}
			value = (map[DN] = value | 2);
		}
	}

	private DataTable GetImportStageTable()
	{
		DataTable dataTable = new DataTable("tvpImportStagedMembers");
		DataColumn dataColumn = new DataColumn();
		dataColumn.DataType = Type.GetType("System.Int64");
		dataColumn.ColumnName = "RecordId";
		dataColumn.ReadOnly = true;
		dataTable.Columns.Add(dataColumn);
		dataColumn = new DataColumn();
		dataColumn.DataType = Type.GetType("System.Boolean");
		dataColumn.ColumnName = "isGroup";
		dataColumn.ReadOnly = true;
		dataTable.Columns.Add(dataColumn);
		dataColumn = new DataColumn();
		dataColumn.DataType = Type.GetType("System.Boolean");
		dataColumn.ColumnName = "isDelete";
		dataColumn.ReadOnly = true;
		dataTable.Columns.Add(dataColumn);
		return dataTable;
	}

	private DataTable GetImportPendingTable()
	{
		DataTable dataTable = new DataTable("tvpImportPendingMembers");
		DataColumn dataColumn = new DataColumn();
		dataColumn.DataType = Type.GetType("System.String");
		dataColumn.ColumnName = "MemberDN";
		dataColumn.ReadOnly = true;
		dataTable.Columns.Add(dataColumn);
		return dataTable;
	}

	private void UpdateStagedAndPendingGroupMembers(Dictionary<string, int> map, List<StagedMember> stagedList, List<string> pendingDeleteList)
	{
		Dictionary<string, int>.Enumerator enumerator = map.GetEnumerator();
		List<StagedMember>.Enumerator enumerator2 = stagedList.GetEnumerator();
		List<string>.Enumerator enumerator3 = pendingDeleteList.GetEnumerator();
		checked
		{
			while (true)
			{
				int i = 0;
				int j = 0;
				int num = 0;
				DataTable importStageTable = GetImportStageTable();
				DataTable importPendingTable = GetImportPendingTable();
				DataTable importPendingTable2 = GetImportPendingTable();
				for (; i < 1000; i++)
				{
					if (!enumerator2.MoveNext())
					{
						break;
					}
					importStageTable.Rows.Add(enumerator2.Current.RecordId, enumerator2.Current.IsGroup, enumerator2.Current.IsDelete);
				}
				for (; j < 1000; j++)
				{
					if (!enumerator3.MoveNext())
					{
						break;
					}
					importPendingTable.Rows.Add(enumerator3.Current);
				}
				while (num < 1000 && enumerator.MoveNext())
				{
					if (enumerator.Current.Value == 0)
					{
						importPendingTable2.Rows.Add(enumerator.Current.Key);
						num++;
					}
				}
				if (i == 0 && j == 0 && num == 0)
				{
					break;
				}
				string dbSchema;
				SqlSession profileDatabaseSqlSession = m_UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
				using SqlCommand sqlCommand = new SqlCommand();
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
				sqlCommand.Parameters.Add("@parentGroupId", SqlDbType.BigInt).Value = Id;
				sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				SqlParameter sqlParameter = sqlCommand.Parameters.AddWithValue("@staged", importStageTable);
				sqlParameter.SqlDbType = SqlDbType.Structured;
				sqlParameter.TypeName = string.Format(CultureInfo.InvariantCulture, "[{0}].[tvpImportStagedMembers]", new object[1] { dbSchema });
				sqlParameter = sqlCommand.Parameters.AddWithValue("@pendingDelete", importPendingTable);
				sqlParameter.SqlDbType = SqlDbType.Structured;
				sqlParameter.TypeName = string.Format(CultureInfo.InvariantCulture, "[{0}].[tvpImportPendingMembers]", new object[1] { dbSchema });
				sqlParameter = sqlCommand.Parameters.AddWithValue("@pendingInsert", importPendingTable2);
				sqlParameter.SqlDbType = SqlDbType.Structured;
				sqlParameter.TypeName = string.Format(CultureInfo.InvariantCulture, "[{0}].[tvpImportPendingMembers]", new object[1] { dbSchema });
				sqlCommand.SetCommandText(dbSchema, "Import_UpdateImportMembers");
				try
				{
					profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
				}
				catch (SqlException ex)
				{
					ULS.SendTraceTag(7422027u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "A database error was encountered while updating staged members for MemberGroup '{0}': {1}.", Id.ToString(CultureInfo.InvariantCulture), ex);
					throw new MembershipException(StringResourceManager.GetString("Exception_MemberGroup_cs13"));
				}
			}
		}
	}

	internal void UpdateGroupMemberIncremental(List<object> members)
	{
		Dictionary<string, int> dictionary = new Dictionary<string, int>();
		Dictionary<long, int> stagedForDeletion = new Dictionary<long, int>();
		List<StagedMember> stagedList = new List<StagedMember>();
		List<string> pendingDeleteList = new List<string>();
		foreach (object member in members)
		{
			dictionary[member.ToString()] = 0;
		}
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@parentGroupId", SqlDbType.BigInt).Value = Id;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.SetCommandText(dbSchema, "Import_GetImportMembers");
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				int ordinal = sqlDataReader.GetOrdinal("RecordId");
				int ordinal2 = sqlDataReader.GetOrdinal("Status");
				int ordinal3 = sqlDataReader.GetOrdinal("DN");
				while (sqlDataReader.Read())
				{
					long @int = sqlDataReader.GetInt64(ordinal);
					int int2 = sqlDataReader.GetInt32(ordinal2);
					string dN = (sqlDataReader.IsDBNull(ordinal3) ? null : sqlDataReader.GetString(ordinal3));
					MergeMembersWithDNMapping(@int, int2, dN, dictionary, stagedList, pendingDeleteList, stagedForDeletion);
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(7422028u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error retrieving all (including staged and pending) members from MemberGroup '{0}': {1}.", Id.ToString(CultureInfo.InvariantCulture), ex);
				throw new MembershipException(StringResourceManager.GetString("Exception_MemberGroup_cs11"));
			}
		}
		UpdateStagedAndPendingGroupMembers(dictionary, stagedList, pendingDeleteList);
	}

	public override ProfileValueCollectionBase GetProfileValueCollection(string propName)
	{
		return new MemberGroupProfileValueCollection(this, propName);
	}

	public override bool IsProfileOwner(UserProfile possibleOwner)
	{
		throw new NotImplementedException();
	}

	public override UserProfileChangeCollection GetChanges()
	{
		throw new NotImplementedException();
	}

	public override UserProfileChangeCollection GetChanges(UserProfileChangeToken changeToken)
	{
		throw new NotImplementedException();
	}

	public override UserProfileChangeCollection GetChanges(ProfileBaseChangeQuery changeQuery)
	{
		throw new NotImplementedException();
	}

	protected internal override int GetViewerRights()
	{
		throw new NotImplementedException();
	}

	internal override void BulkPropertiesUpdate(long importExportId, Hashtable properties, string sourceReference)
	{
		bool flag = properties.ContainsKey("PreferredName");
		if (!string.IsNullOrEmpty(sourceReference) && string.CompareOrdinal(SourceReference, sourceReference) != 0)
		{
			if (!flag && string.CompareOrdinal(DisplayName, Microsoft.Office.Server.UserProfiles.MembershipGlobal.GetDisplayNameFromSourceReference(SourceReference)) == 0)
			{
				flag = true;
			}
			SourceReference = sourceReference;
		}
		if (flag)
		{
			string text = Microsoft.Office.Server.UserProfiles.MembershipGlobal.GetSafeStringFromImport(properties, "PreferredName", null);
			if (string.IsNullOrEmpty(text))
			{
				text = Microsoft.Office.Server.UserProfiles.MembershipGlobal.GetDisplayNameFromSourceReference(SourceReference);
			}
			DisplayName = text;
		}
		if (properties.ContainsKey("MailNickName"))
		{
			MailNickName = Microsoft.Office.Server.UserProfiles.MembershipGlobal.GetSafeStringFromImport(properties, "MailNickName", null);
		}
		if (properties.ContainsKey("Description"))
		{
			Description = Microsoft.Office.Server.UserProfiles.MembershipGlobal.GetSafeStringFromImport(properties, "Description", string.Empty);
		}
		if (properties.ContainsKey("Url"))
		{
			Url = Microsoft.Office.Server.UserProfiles.MembershipGlobal.GetSafeStringFromImport(properties, "Url", null);
		}
		if (properties.ContainsKey("GroupType"))
		{
			GroupType = Microsoft.Office.Server.UserProfiles.MembershipGlobal.GetSafeInt64FromImport(properties, "GroupType", 1L);
		}
		if (properties.ContainsKey("domain"))
		{
			m_DataSource = Microsoft.Office.Server.UserProfiles.MembershipGlobal.GetSafeStringFromImport(properties, "domain", null);
		}
		if (properties.ContainsKey("SID"))
		{
			m_bSID = Microsoft.Office.Server.UserProfiles.MembershipGlobal.GetSafeBinaryFromImport(properties, "SID", null);
		}
		Commit();
		if (properties.ContainsKey("Member"))
		{
			if (!m_UserProfileManager.UserProfileApplicationProxy.ImportExportPostProcessingPerfEnabled)
			{
				UpdateGroupMember(importExportId, properties["Member"] as List<object>);
			}
			else
			{
				UpdateGroupMemberIncremental(properties["Member"] as List<object>);
			}
		}
	}

	internal override void RemoveProfile(long importExportId)
	{
		Delete();
	}

	internal void InitProfileValueCollection(ProfileValueCollectionBase collection, string propertyName)
	{
		switch (propertyName)
		{
		case "SourceReference":
			collection.SetUnvalidatedValue(SourceReference, setDirty: false);
			break;
		case "SID":
			collection.SetUnvalidatedValue(SID(), setDirty: false);
			break;
		case "PreferredName":
			collection.SetUnvalidatedValue(DisplayName, setDirty: false);
			break;
		case "Description":
			if (!string.IsNullOrEmpty(Description))
			{
				collection.SetUnvalidatedValue(Description, setDirty: false);
			}
			break;
		case "Url":
			if (!string.IsNullOrEmpty(m_strUrl))
			{
				collection.SetUnvalidatedValue(m_strUrl, setDirty: false);
			}
			break;
		case "Member":
		{
			string[] groupMembers = GetGroupMembers();
			if (groupMembers != null && groupMembers.Length > 0)
			{
				string[] array = groupMembers;
				foreach (string value in array)
				{
					collection.AddUnvalidatedValue(value, setDirty: false);
				}
			}
			break;
		}
		case "GroupType":
			collection.SetUnvalidatedValue(GroupType, setDirty: false);
			break;
		case "MailNickName":
			if (!string.IsNullOrEmpty(m_strMailNickName) && string.CompareOrdinal(m_strMailNickName, "(null)") != 0)
			{
				collection.SetUnvalidatedValue(m_strMailNickName, setDirty: false);
			}
			break;
		case "domain":
			collection.SetUnvalidatedValue(DataSource, setDirty: false);
			break;
		default:
			throw new PropertyNotDefinedException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_MemberGroup_cs15"), new object[1] { propertyName }));
		}
	}
}
