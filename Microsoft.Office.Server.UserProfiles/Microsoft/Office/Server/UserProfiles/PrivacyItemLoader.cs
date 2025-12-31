using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal class PrivacyItemLoader
{
	private Dictionary<Privacy, List<Colleague>> m_htColleagues = new Dictionary<Privacy, List<Colleague>>();

	private Dictionary<Privacy, Dictionary<long, Microsoft.Office.Server.UserProfiles.ColleagueData>> m_htColleaguesData = new Dictionary<Privacy, Dictionary<long, Microsoft.Office.Server.UserProfiles.ColleagueData>>();

	private Dictionary<Privacy, List<long>> m_htColleaguesID = new Dictionary<Privacy, List<long>>();

	private Dictionary<Privacy, List<QuickLink>> m_htQuickLinks = new Dictionary<Privacy, List<QuickLink>>();

	private Dictionary<Privacy, List<Membership>> m_htMemberships = new Dictionary<Privacy, List<Membership>>();

	private Dictionary<Privacy, List<Membership>> m_htMembershipsNotRequiringSecurityTrim = new Dictionary<Privacy, List<Membership>>();

	private Dictionary<Privacy, List<Membership>> m_htMembershipsPendingSecurityTrim = new Dictionary<Privacy, List<Membership>>();

	private Dictionary<Privacy, List<Membership>> m_htCommonMemberships = new Dictionary<Privacy, List<Membership>>();

	private List<PersonalizationLink> m_alPersonalizationLinks;

	private UserProfile m_objOwnerProfile;

	private long m_viewerRecordId = -1L;

	private bool m_viewerRecordIdIsSet;

	private Guid PartitionID => m_objOwnerProfile.PartitionID;

	internal int MySiteHostCompatibilityVersion => m_objOwnerProfile.UserProfileManager.MySiteHostCompatibilityLevel;

	internal long ViewerRecordId
	{
		get
		{
			if (!m_viewerRecordIdIsSet)
			{
				try
				{
					m_viewerRecordId = ProfileLoader.GetProfileLoader(m_objOwnerProfile.UserProfileManager.UserProfileApplicationProxy, m_objOwnerProfile.UserProfileManager.PartitionID).GetUserProfileRecordId();
				}
				catch (UserNotFoundException)
				{
				}
				m_viewerRecordIdIsSet = true;
			}
			return m_viewerRecordId;
		}
		private set
		{
			if (!m_viewerRecordIdIsSet)
			{
				m_viewerRecordId = value;
				m_viewerRecordIdIsSet = true;
			}
		}
	}

	internal PrivacyItemLoader(UserProfile userProfile)
	{
		m_objOwnerProfile = userProfile;
		if (userProfile.IsSelf)
		{
			ViewerRecordId = userProfile.RecordId;
		}
	}

	internal List<Colleague> GetColleagues(Privacy privacyLevel)
	{
		List<long> list = null;
		Dictionary<long, Microsoft.Office.Server.UserProfiles.ColleagueData> dictionary = null;
		if (!m_htColleagues.ContainsKey(privacyLevel))
		{
			if (m_objOwnerProfile.ColleagueData != null && privacyLevel == Privacy.Private && m_objOwnerProfile.IsSelf)
			{
				dictionary = new Dictionary<long, Microsoft.Office.Server.UserProfiles.ColleagueData>();
				list = new List<long>();
				foreach (Microsoft.Office.Server.UserProfiles.ColleagueData colleagueDatum in m_objOwnerProfile.ColleagueData)
				{
					list.Add(colleagueDatum.RecordID);
					dictionary.Add(colleagueDatum.RecordID, colleagueDatum);
				}
			}
			else
			{
				EnsureAllItemsLoaded(privacyLevel);
				list = m_htColleaguesID[privacyLevel];
				dictionary = m_htColleaguesData[privacyLevel];
			}
			List<Colleague> list2 = new List<Colleague>();
			if (list != null && list.Count > 0)
			{
				List<UserProfile> list3 = new List<UserProfile>();
				long lFailedCount = 0L;
				list3 = Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserProfiles(m_objOwnerProfile.UserProfileManager, list, includeNullsForUnresolvableUsers: false, ref lFailedCount);
				foreach (UserProfile item2 in list3)
				{
					if (item2 != null && dictionary != null)
					{
						Microsoft.Office.Server.UserProfiles.ColleagueData colleagueData = dictionary[item2.RecordId];
						if (colleagueData != null)
						{
							Colleague item = new Colleague(m_objOwnerProfile, item2, colleagueData.LinkID, colleagueData.GroupType, colleagueData.GroupTitle, colleagueData.IsInWorkgroup, colleagueData.ColleaguePrivacyLevel);
							list2.Add(item);
						}
					}
				}
			}
			list2.Sort(PrivacyItemManagerBase<Colleague>.CompareByGroupAndTitle);
			m_htColleagues[privacyLevel] = list2;
		}
		return m_htColleagues[privacyLevel];
	}

	internal bool ColleaguesLoaded()
	{
		return ColleaguesLoaded(Privacy.Private);
	}

	internal bool ColleaguesLoaded(Privacy privacyLevel)
	{
		return m_htColleagues.ContainsKey(privacyLevel);
	}

	internal List<long> GetColleagueIDs(int? mySiteHostCompatibilityVersion = null)
	{
		return GetColleagueIDs(Privacy.Private, mySiteHostCompatibilityVersion);
	}

	internal List<long> GetColleagueIDs(Privacy privacyLevel, int? mySiteHostCompatibilityVersion = null)
	{
		EnsureAllItemsLoaded(privacyLevel, mySiteHostCompatibilityVersion);
		return m_htColleaguesID[privacyLevel];
	}

	internal bool ColleagueIDsLoaded()
	{
		return ColleagueIDsLoaded(Privacy.Private);
	}

	internal bool ColleagueIDsLoaded(Privacy privacyLevel)
	{
		return m_htColleaguesID.ContainsKey(privacyLevel);
	}

	internal List<QuickLink> GetLinks(Privacy privacyLevel)
	{
		EnsureAllItemsLoaded(privacyLevel);
		return m_htQuickLinks[privacyLevel];
	}

	internal List<PersonalizationLink> GetPersonalizationLinks(Privacy privacyLevel)
	{
		if (m_alPersonalizationLinks == null)
		{
			EnsureAllItemsLoaded(privacyLevel);
		}
		return m_alPersonalizationLinks;
	}

	internal void Refresh()
	{
		m_htQuickLinks.Clear();
		m_htColleagues.Clear();
		m_htColleaguesData.Clear();
		m_htMemberships.Clear();
		m_alPersonalizationLinks = null;
	}

	internal List<Membership> GetMemberships(Privacy privacyLevel)
	{
		EnsureAllItemsLoaded(privacyLevel);
		if (!m_htMemberships.ContainsKey(privacyLevel))
		{
			List<Membership> list = new List<Membership>();
			list.AddRange(GetMembershipsNotRequiringSecurityTrim(privacyLevel));
			list.AddRange(GetMembershipsRequiringSecurityTrim(privacyLevel));
			list.Sort(MembershipManager.CompareByGroupAndSize);
			m_htMemberships[privacyLevel] = list;
		}
		return m_htMemberships[privacyLevel];
	}

	private List<Membership> GetMembershipsNotRequiringSecurityTrim(Privacy privacyLevel)
	{
		EnsureAllItemsLoaded(privacyLevel);
		return m_htMembershipsNotRequiringSecurityTrim[privacyLevel];
	}

	private List<Membership> GetMembershipsPendingSecurityTrim(Privacy privacyLevel)
	{
		EnsureAllItemsLoaded(privacyLevel);
		return m_htMembershipsPendingSecurityTrim[privacyLevel];
	}

	private List<Membership> GetTrimmedMemberships(List<Membership> trimmableMemberships)
	{
		List<Membership> list = new List<Membership>();
		if (trimmableMemberships.Count > 0)
		{
			Microsoft.Office.Server.UserProfiles.SiteACLValidator<Membership> siteACLValidator = new Microsoft.Office.Server.UserProfiles.SiteACLValidator<Membership>();
			foreach (Membership trimmableMembership in trimmableMemberships)
			{
				siteACLValidator.AddSite(trimmableMembership.MembershipGroup.SourceReference, trimmableMembership);
			}
			list.AddRange(siteACLValidator.TrimmedMemberships());
		}
		return list;
	}

	private List<Membership> GetMembershipsRequiringSecurityTrim(Privacy privacyLevel)
	{
		return GetTrimmedMemberships(GetMembershipsPendingSecurityTrim(privacyLevel));
	}

	internal List<Membership> GetCommonMemberships(Privacy privacyLevel)
	{
		EnsureAllItemsLoaded(privacyLevel);
		if (!m_htCommonMemberships.ContainsKey(privacyLevel))
		{
			List<Membership> list = new List<Membership>();
			UserProfile userProfile = ProfileLoader.GetProfileLoader(m_objOwnerProfile.UserProfileManager.UserProfileApplicationProxy, m_objOwnerProfile.UserProfileManager.PartitionID).GetUserProfile();
			List<Membership> list2 = new List<Membership>(userProfile.Memberships.GetItems(privacyLevel));
			List<Membership> list3 = new List<Membership>();
			list3.AddRange(GetMembershipsNotRequiringSecurityTrim(privacyLevel));
			list3.AddRange(GetMembershipsPendingSecurityTrim(privacyLevel));
			list = m_objOwnerProfile.Memberships.MergeJoin(list3.ToArray(), list2.ToArray());
			list.Sort(MembershipManager.CompareByGroupAndSize);
			m_htCommonMemberships[privacyLevel] = list;
		}
		return m_htCommonMemberships[privacyLevel];
	}

	internal void AddViewerRecordIdToSqlCommand(SqlCommand cmd)
	{
		if (ViewerRecordId >= 0)
		{
			cmd.Parameters.Add("@ViewerRecordId", SqlDbType.BigInt).Value = ViewerRecordId;
		}
		else
		{
			cmd.Parameters.Add("@ViewerRecordId", SqlDbType.BigInt).Value = DBNull.Value;
		}
	}

	internal Privacy GetColleaguePrivacy(SqlDataReader dataReader, long viewerRecordId, long colleagueRecordId, int mySiteHostCompatibilityVersion)
	{
		Privacy @int = (Privacy)dataReader.GetInt32(1);
		return GetColleaguePrivacy(@int, viewerRecordId, colleagueRecordId, mySiteHostCompatibilityVersion);
	}

	internal Privacy GetColleaguePrivacy(Privacy oldPrivacy, long viewerRecordId, long colleagueRecordId, int mySiteHostCompatibilityVersion)
	{
		if (mySiteHostCompatibilityVersion >= 15)
		{
			if (!m_objOwnerProfile.IsPeopleListPublic && viewerRecordId != colleagueRecordId)
			{
				return Privacy.Private;
			}
			return Privacy.Public;
		}
		return oldPrivacy;
	}

	internal Privacy GetColleaguePrivacy(SqlDataReader dataReader, long viewerRecordId, long colleagueRecordId)
	{
		return GetColleaguePrivacy(dataReader, viewerRecordId, colleagueRecordId, MySiteHostCompatibilityVersion);
	}

	internal static Microsoft.Office.Server.UserProfiles.ColleagueData GetColleagueData(SqlDataReader dataReader, long? colleagueRecordId, Privacy? itemPrivacy)
	{
		Microsoft.Office.Server.UserProfiles.ColleagueData colleagueData = new Microsoft.Office.Server.UserProfiles.ColleagueData();
		if (colleagueRecordId.HasValue)
		{
			colleagueData.RecordID = colleagueRecordId.Value;
		}
		else
		{
			colleagueData.RecordID = (long)dataReader["ColleagueRecordId"];
		}
		colleagueData.LinkID = dataReader.GetInt64(0);
		colleagueData.GroupType = (ColleagueGroupType)dataReader.GetByte(2);
		colleagueData.GroupTitle = dataReader.GetString(3);
		if (itemPrivacy.HasValue)
		{
			colleagueData.ColleaguePrivacyLevel = itemPrivacy.Value;
		}
		else
		{
			colleagueData.ColleaguePrivacyLevel = (Privacy)dataReader.GetInt32(1);
		}
		colleagueData.IsInWorkgroup = dataReader.GetBoolean(4);
		return colleagueData;
	}

	internal void EnsureAllItemsLoaded(Privacy privacyLevel, int? mySiteHostCompatibilityVersion = null)
	{
		if (m_htQuickLinks.ContainsKey(privacyLevel))
		{
			return;
		}
		Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ValidatedPrivacyArgument(privacyLevel);
		if (privacyLevel != Privacy.Private)
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForRead(m_objOwnerProfile);
		}
		List<QuickLink> list = new List<QuickLink>();
		List<Membership> list2 = new List<Membership>();
		List<Membership> list3 = new List<Membership>();
		List<PersonalizationLink> list4 = new List<PersonalizationLink>();
		Dictionary<long, Microsoft.Office.Server.UserProfiles.ColleagueData> dictionary = new Dictionary<long, Microsoft.Office.Server.UserProfiles.ColleagueData>();
		List<long> list5 = new List<long>();
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_objOwnerProfile.UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "QuickLinksRetrieveAllItems");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = m_objOwnerProfile.RecordId;
			AddViewerRecordIdToSqlCommand(sqlCommand);
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				int num = 1073741824;
				if (sqlDataReader.Read())
				{
					num = sqlDataReader.GetInt32(sqlDataReader.GetOrdinal("ViewerRights"));
				}
				sqlDataReader.NextResult();
				if (m_objOwnerProfile.ProfileManager.IgnoreUserPrivacy)
				{
					num = UserProfile.AllViewerRights;
				}
				PrivacyPolicyItem policy = Colleague.GetPolicy(m_objOwnerProfile);
				while (sqlDataReader.Read())
				{
					try
					{
						long num2 = (long)sqlDataReader["ColleagueRecordId"];
						Privacy colleaguePrivacy = GetColleaguePrivacy(sqlDataReader, ViewerRecordId, num2, mySiteHostCompatibilityVersion ?? MySiteHostCompatibilityVersion);
						if (!PrivacyItem.IsItemFilteredOutDueToPrivacy(num, (int)privacyLevel, policy, colleaguePrivacy))
						{
							Microsoft.Office.Server.UserProfiles.ColleagueData colleagueData = GetColleagueData(sqlDataReader, num2, colleaguePrivacy);
							list5.Add(colleagueData.RecordID);
							dictionary.Add(colleagueData.RecordID, colleagueData);
						}
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1869375096u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "PrivacyItemLoader.LoadAllItems: Error loading one of the colleagues for '{0}', ignored: {1}.", m_objOwnerProfile.ID.ToString(), ex);
					}
				}
				if (sqlDataReader.NextResult())
				{
					while (sqlDataReader.Read())
					{
						try
						{
							Guid guid = sqlDataReader.GetGuid(4);
							if (guid == PrivacyPolicyIdConstants.MyLinksOnMySite)
							{
								QuickLink quickLink = new QuickLink(m_objOwnerProfile, sqlDataReader);
								if (!quickLink.IsItemFilteredOutDueToPrivacy(num, (int)privacyLevel))
								{
									list.Add(quickLink);
								}
							}
							else if (guid == PrivacyPolicyIdConstants.MyPersonalizationLinksOnMySite)
							{
								PersonalizationLink personalizationLink = new PersonalizationLink(m_objOwnerProfile, sqlDataReader);
								if (!personalizationLink.IsItemFilteredOutDueToPrivacy(num, (int)privacyLevel))
								{
									list4.Add(personalizationLink);
								}
							}
						}
						catch (Exception ex2)
						{
							ULS.SendTraceTag(1869375097u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "PrivacyItemLoader.LoadAllItems: Error loading one of the links for '{0}', ignored: {1}.", m_objOwnerProfile.ID.ToString(), ex2);
						}
					}
				}
				if (sqlDataReader.NextResult())
				{
					while (sqlDataReader.Read())
					{
						try
						{
							Membership membership = new Membership(m_objOwnerProfile, sqlDataReader);
							if (!membership.IsItemFilteredOutDueToPrivacy(num, (int)privacyLevel))
							{
								if (membership.MembershipGroup.Source == MembershipSource.SharePointSite && (num & 0x10) == 0)
								{
									list2.Add(membership);
								}
								else
								{
									list3.Add(membership);
								}
							}
						}
						catch (Exception ex3)
						{
							ULS.SendTraceTag(1869375098u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "PrivacyItemLoader.LoadAllItems: Error loading one of the memberships for '{0}', ignored: {1}.", m_objOwnerProfile.ID.ToString(), ex3);
						}
					}
				}
			}
			catch (Exception ex4)
			{
				ULS.SendTraceTag(1869375329u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "PrivacyItemLoader.LoadAllItems: Error loading links array for user '{0}': {1}.", m_objOwnerProfile.ID.ToString(), ex4);
				throw new PrivacyItemDataException(StringResourceManager.GetString("Exception_mylinks_cs0"));
			}
		}
		list.Sort(PrivacyItemManagerBase<QuickLink>.CompareByGroupAndTitle);
		list4.Sort(PrivacyItemManagerBase<PersonalizationLink>.CompareByGroupAndTitle);
		m_htQuickLinks[privacyLevel] = list;
		m_htMembershipsPendingSecurityTrim[privacyLevel] = list2;
		m_htMembershipsNotRequiringSecurityTrim[privacyLevel] = list3;
		m_alPersonalizationLinks = list4;
		m_htColleaguesID[privacyLevel] = list5;
		m_htColleaguesData[privacyLevel] = dictionary;
	}

	internal Microsoft.Office.Server.UserProfiles.ColleagueCreatePrerequisiteData CheckColleagueManagerCreatePrerequisites(UserProfile colleagueProfile)
	{
		try
		{
			Microsoft.Office.Server.UserProfiles.ColleagueCreatePrerequisiteData colleagueCreatePrerequisiteData = new Microsoft.Office.Server.UserProfiles.ColleagueCreatePrerequisiteData();
			Microsoft.Office.Server.UserProfiles.PeopleData peopleData = Microsoft.Office.Server.UserProfiles.PeopleData.GetPeopleData(m_objOwnerProfile, PeopleDataTypes.FollowingCount | PeopleDataTypes.IsFollowingAndFollowed, m_objOwnerProfile.AccountName, m_objOwnerProfile, colleagueProfile.AccountName, colleagueProfile);
			colleagueCreatePrerequisiteData.ColleagueCount = peopleData.MyFollowingCount;
			colleagueCreatePrerequisiteData.IsFollowing = peopleData.AmIFollowing(colleagueProfile);
			colleagueCreatePrerequisiteData.IsFollowedBy = peopleData.AmIFollowedBy(colleagueProfile);
			return colleagueCreatePrerequisiteData;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(872457u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "PrivacyItemLoader.CheckColleagueManagerCreatePrerequisites: Error loading count and following relationship array for user '{0}': {1}.", m_objOwnerProfile.ID.ToString(), ex);
			throw new PrivacyItemDataException(StringResourceManager.GetString("Exception_mylinks_cs28"));
		}
	}

	internal bool CheckColleagueRelationship(long colleagueRecordId)
	{
		List<long> list = new List<long>();
		list.Add(colleagueRecordId);
		return CheckColleagueRelationships(list)[colleagueRecordId];
	}

	internal bool CheckColleagueRelationship(Guid colleagueUserId)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_objOwnerProfile.UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_objOwnerProfile.PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "QuickLinksRetrieveColleagueFromUserId");
		sqlCommand.Parameters.Add("@ColleagueUserId", SqlDbType.UniqueIdentifier).Value = colleagueUserId;
		Dictionary<long, bool> dictionary = new Dictionary<long, bool>();
		CheckColleagueRelationshipsHelper(dictionary, sqlCommand, profileDatabaseSqlSession);
		return dictionary.Count > 0;
	}

	internal Colleague GetColleagueObject(long colleagueRecordId)
	{
		Colleague colleague = GetColleagueObjects(new long[1] { colleagueRecordId })[colleagueRecordId];
		if (colleague == null)
		{
			throw new PrivacyItemNotFoundException(StringResourceManager.GetString((MySiteHostCompatibilityVersion >= 15) ? "Exception_mylinks_cs5V15" : "Exception_mylinks_cs5"));
		}
		return colleague;
	}

	internal Dictionary<long, bool> CheckColleagueRelationships(IEnumerable<long> recordIds)
	{
		Dictionary<long, bool> dictionary = new Dictionary<long, bool>();
		foreach (long recordId in recordIds)
		{
			dictionary[recordId] = false;
		}
		StringBuilder stringBuilder = new StringBuilder();
		bool flag = false;
		foreach (long recordId2 in recordIds)
		{
			if (recordId2 == m_objOwnerProfile.RecordId)
			{
				continue;
			}
			string text = recordId2.ToString(CultureInfo.InvariantCulture);
			if (checked(text.Length + stringBuilder.Length) >= 4000)
			{
				using (SqlCommand sqlCommand = new SqlCommand())
				{
					string dbSchema;
					SqlSession profileDatabaseSqlSession = m_objOwnerProfile.UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_objOwnerProfile.PartitionID, out dbSchema);
					sqlCommand.CommandType = CommandType.StoredProcedure;
					sqlCommand.SetCommandText(dbSchema, "QuickLinksRetrieveColleaguesFromRecordIds");
					sqlCommand.Parameters.Add("@KeyValue", SqlDbType.NVarChar, 4000).Value = stringBuilder.ToString();
					CheckColleagueRelationshipsHelper(dictionary, sqlCommand, profileDatabaseSqlSession);
				}
				stringBuilder = new StringBuilder();
			}
			else if (flag)
			{
				stringBuilder.Append(";");
			}
			stringBuilder.Append(text);
			flag = true;
		}
		if (stringBuilder.ToString().Length > 0)
		{
			using SqlCommand sqlCommand2 = new SqlCommand();
			string dbSchema2;
			SqlSession profileDatabaseSqlSession2 = m_objOwnerProfile.UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_objOwnerProfile.PartitionID, out dbSchema2);
			sqlCommand2.CommandType = CommandType.StoredProcedure;
			sqlCommand2.SetCommandText(dbSchema2, "QuickLinksRetrieveColleaguesFromRecordIds");
			sqlCommand2.Parameters.Add("@KeyValue", SqlDbType.NVarChar, 4000).Value = stringBuilder.ToString();
			CheckColleagueRelationshipsHelper(dictionary, sqlCommand2, profileDatabaseSqlSession2);
		}
		return dictionary;
	}

	internal void CheckColleagueRelationshipsHelper(Dictionary<long, bool> relationships, SqlCommand cmd, SqlSession sqlSession)
	{
		cmd.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_objOwnerProfile.PartitionID;
		cmd.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		cmd.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = m_objOwnerProfile.RecordId;
		AddViewerRecordIdToSqlCommand(cmd);
		try
		{
			using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(cmd, CommandBehavior.CloseConnection);
			int viewerRights = 1073741824;
			if (sqlDataReader.Read())
			{
				viewerRights = sqlDataReader.GetInt32(sqlDataReader.GetOrdinal("ViewerRights"));
			}
			sqlDataReader.NextResult();
			if (m_objOwnerProfile.ProfileManager.IgnoreUserPrivacy)
			{
				viewerRights = UserProfile.AllViewerRights;
			}
			PrivacyPolicyItem policy = Colleague.GetPolicy(m_objOwnerProfile);
			while (sqlDataReader.Read())
			{
				try
				{
					long num = (long)sqlDataReader["ColleagueRecordId"];
					Privacy colleaguePrivacy = GetColleaguePrivacy(sqlDataReader, ViewerRecordId, num);
					if (!PrivacyItem.IsItemFilteredOutDueToPrivacy(viewerRights, 16, policy, colleaguePrivacy))
					{
						relationships[num] = true;
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(86241u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "PrivacyItemLoader.CheckColleagueRelationshipsHelper: Error checking one of the colleague relationships for '{0}', ignored: {1}.", m_objOwnerProfile.ID.ToString(), ex);
				}
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(86242u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "PrivacyItemLoader.CheckColleagueRelationshipsHelper: Error checking colleague relationships for user '{0}': {1}.", m_objOwnerProfile.ID.ToString(), ex2);
			throw new PrivacyItemDataException(StringResourceManager.GetString("Exception_mylinks_cs27"));
		}
	}

	internal Dictionary<long, Colleague> GetColleagueObjects(long[] recordIds)
	{
		Dictionary<long, Colleague> dictionary = new Dictionary<long, Colleague>();
		foreach (long key in recordIds)
		{
			dictionary[key] = null;
		}
		int num = 0;
		int j = 0;
		checked
		{
			while (j < recordIds.Length)
			{
				StringBuilder stringBuilder = new StringBuilder();
				for (; j < recordIds.Length; j++)
				{
					string text = recordIds[j].ToString(CultureInfo.InvariantCulture);
					if (text.Length + stringBuilder.Length >= 4000)
					{
						break;
					}
					if (j != num)
					{
						stringBuilder.Append(";");
					}
					stringBuilder.Append(text);
				}
				num = j;
				using SqlCommand sqlCommand = new SqlCommand();
				string dbSchema;
				SqlSession profileDatabaseSqlSession = m_objOwnerProfile.UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_objOwnerProfile.PartitionID, out dbSchema);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(dbSchema, "QuickLinksRetrieveColleaguesFromRecordIds");
				sqlCommand.Parameters.Add("@KeyValue", SqlDbType.NVarChar, 4000).Value = stringBuilder.ToString();
				GetColleagueObjectsHelper(dictionary, sqlCommand, profileDatabaseSqlSession);
			}
			return dictionary;
		}
	}

	internal void GetColleagueObjectsHelper(Dictionary<long, Colleague> relationships, SqlCommand cmd, SqlSession sqlSession)
	{
		cmd.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_objOwnerProfile.PartitionID;
		cmd.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		cmd.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = m_objOwnerProfile.RecordId;
		AddViewerRecordIdToSqlCommand(cmd);
		try
		{
			using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(cmd, CommandBehavior.CloseConnection);
			int viewerRights = 1073741824;
			if (sqlDataReader.Read())
			{
				viewerRights = sqlDataReader.GetInt32(sqlDataReader.GetOrdinal("ViewerRights"));
			}
			sqlDataReader.NextResult();
			if (m_objOwnerProfile.ProfileManager.IgnoreUserPrivacy)
			{
				viewerRights = UserProfile.AllViewerRights;
			}
			PrivacyPolicyItem policy = Colleague.GetPolicy(m_objOwnerProfile);
			while (sqlDataReader.Read())
			{
				try
				{
					long num = (long)sqlDataReader["ColleagueRecordId"];
					Privacy colleaguePrivacy = GetColleaguePrivacy(sqlDataReader, ViewerRecordId, num);
					if (!PrivacyItem.IsItemFilteredOutDueToPrivacy(viewerRights, 16, policy, colleaguePrivacy))
					{
						UserProfile userProfile = Microsoft.Office.Server.UserProfiles.UserProfileCache.GetUserProfile(m_objOwnerProfile.UserProfileManager, num, Guid.Empty, null, null, null, doNotResolveToMasterAccount: true);
						long @int = sqlDataReader.GetInt64(0);
						ColleagueGroupType groupType = (ColleagueGroupType)sqlDataReader.GetByte(2);
						string strGroup = sqlDataReader.GetString(3);
						bool boolean = sqlDataReader.GetBoolean(4);
						relationships[num] = new Colleague(m_objOwnerProfile, userProfile, @int, groupType, strGroup, boolean, colleaguePrivacy);
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(86243u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "PrivacyItemLoader.GetColleagueObjectsHelper: Error getting one of the colleague relationships for '{0}', ignored: {1}.", m_objOwnerProfile.ID.ToString(), ex);
				}
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(86272u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "PrivacyItemLoader.GetColleagueObjectsHelper: Error getting colleague relationships for user '{0}': {1}.", m_objOwnerProfile.ID.ToString(), ex2);
			throw new PrivacyItemDataException(StringResourceManager.GetString("Exception_mylinks_cs27"));
		}
	}
}
