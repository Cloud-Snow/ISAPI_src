using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Linq;
using System.Security.Permissions;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal class PeopleData
{
	private delegate bool IsKeyValueDelegate<TKey, TValue>(TKey key, TValue value);

	private class DataItems
	{
		internal UserProfile PersonProfile { get; set; }

		internal PrivacyPolicyItem PrivacyPolicy { get; set; }

		internal int OwnerRights { get; set; }

		internal int FollowingCount { get; set; }

		internal List<long> FollowingIdList { get; set; }

		internal List<UserProfile> FollowingProfileList { get; set; }

		internal List<long> CommonFollowingIdList { get; set; }

		internal List<UserProfile> FollowerProfileList { get; set; }

		internal List<long> FollowedIdList { get; set; }

		internal List<UserProfile> FollowSuggestionProfileList { get; set; }

		internal DateTime FollowSuggestionLastUpdated { get; set; }

		internal int AmIFollowing { get; set; }

		internal int AmIFollowedBy { get; set; }

		internal DataItems()
		{
			PersonProfile = null;
			PrivacyPolicy = null;
			OwnerRights = 1073741824;
			FollowingCount = -1;
			FollowingIdList = null;
			FollowingProfileList = null;
			CommonFollowingIdList = null;
			FollowerProfileList = null;
			FollowedIdList = null;
			FollowSuggestionProfileList = null;
			FollowSuggestionLastUpdated = DateTime.MinValue;
			AmIFollowing = -1;
			AmIFollowedBy = -1;
		}
	}

	private class PersonData
	{
		internal int FollowingCount { get; set; }

		internal List<PersonProperties> FollowingList { get; set; }

		internal List<PersonProperties> FollowerList { get; set; }

		internal List<PersonProperties> FollowSuggestionList { get; set; }

		internal List<UserProfile> FollowingProfileList { get; set; }

		internal List<UserProfile> FollowerProfileList { get; set; }

		internal List<UserProfile> FollowSuggestionProfileList { get; set; }

		internal DateTime FollowSuggestionLastUpdated { get; set; }

		internal PersonData()
		{
			FollowingCount = -1;
			FollowingList = null;
			FollowerList = null;
			FollowSuggestionList = null;
			FollowingProfileList = null;
			FollowerProfileList = null;
			FollowSuggestionProfileList = null;
			FollowSuggestionLastUpdated = DateTime.MinValue;
		}
	}

	private const string SqlProc_QuickLinksGetPeopleData = "QuickLinksGetPeopleData";

	private const string SqlArgName_PartitionID = "@PartitionID";

	private const string SqlArgName_ViewerRecordID = "@ViewerRecordID";

	private const string SqlArgName_DataTypes = "@DataTypes";

	private const string SqlArgName_AccountName = "@AccountName";

	private const string SqlArgName_RecordID = "@RecordID";

	private const string SqlArgName_ColleagueAccountName = "@ColleagueAccountName";

	private const string SqlArgName_ColleagueRecordID = "@ColleagueRecordID";

	private const string SqlArgName_CorrelationID = "@CorrelationID";

	private const string RecField_ViewerRights = "ViewerRights";

	private const string RecField_ColleagueRecordId = "ColleagueRecordId";

	private const string RecField_FollowingCount = "FollowingCount";

	private const string RecField_IsFollowing = "IsFollowing";

	private const string RecField_IsFollowed = "IsFollowed";

	private const string RecField_AccountName = "AccountName";

	private const string RecField_Weight = "Weight";

	private const string RecField_LastUpdatedTime = "LastUpdatedTime";

	private const PeopleDataTypes PeopleDataTypes_All = PeopleDataTypes.Following | PeopleDataTypes.Followers | PeopleDataTypes.FollowSuggestions | PeopleDataTypes.FollowingCount | PeopleDataTypes.IsFollowing | PeopleDataTypes.IsFollowingAndFollowed;

	private const PeopleDataTypes PrivacyDataTypes = PeopleDataTypes.Following | PeopleDataTypes.Followers | PeopleDataTypes.IsFollowing;

	private const PeopleDataTypes ViewerOnlyDataTypes = PeopleDataTypes.FollowSuggestions | PeopleDataTypes.FollowingCount | PeopleDataTypes.IsFollowingAndFollowed;

	private const PeopleDataTypes FollowRelationDataTypes = PeopleDataTypes.IsFollowing | PeopleDataTypes.IsFollowingAndFollowed;

	private static readonly long[] PeoplePropertyIDs = new long[20]
	{
		1L, 2L, 3L, 6L, 7L, 9L, 13L, 14L, 22L, 23L,
		5009L, 5040L, 5042L, 5061L, 5062L, 5065L, 5091L, 5096L, 5097L, 5098L
	};

	private UserProfile m_ownerProfile;

	private Dictionary<string, UserProfile> m_userProfileDictionary;

	private DateTime SuggestionLastUpdateTimeOverride = DateTime.MinValue;

	private Dictionary<long, PersonData> PeopleDictionary { get; set; }

	private Dictionary<string, Dictionary<string, bool>> IsFollowingDictionary { get; set; }

	internal int MyFollowingCount
	{
		get
		{
			if (m_ownerProfile.ColleagueData != null)
			{
				return m_ownerProfile.ColleagueData.Count;
			}
			if (m_ownerProfile.PrivacyItemLoader.ColleagueIDsLoaded())
			{
				return m_ownerProfile.PrivacyItemLoader.GetColleagueIDs().Count;
			}
			if (m_ownerProfile.PrivacyItemLoader.ColleaguesLoaded())
			{
				return m_ownerProfile.PrivacyItemLoader.GetColleagues(Privacy.Private).Count;
			}
			if (!IsMyFollowingCountLoaded())
			{
				LoadMyData(PeopleDataTypes.FollowingCount);
			}
			if (PeopleDictionary != null && PeopleDictionary.ContainsKey(m_ownerProfile.RecordId) && PeopleDictionary[m_ownerProfile.RecordId].FollowingCount > -1)
			{
				return PeopleDictionary[m_ownerProfile.RecordId].FollowingCount;
			}
			return 0;
		}
	}

	internal List<PersonProperties> MyFollowingList
	{
		get
		{
			if (m_ownerProfile.PrivacyItemLoader.ColleaguesLoaded())
			{
				return (List<PersonProperties>)GetMyFollowingList();
			}
			if (!IsFollowingDataLoaded(m_ownerProfile.AccountName))
			{
				LoadMyData(PeopleDataTypes.Following);
			}
			return (List<PersonProperties>)GetPeopleList(m_ownerProfile.AccountName, PeopleDataTypes.Following);
		}
	}

	internal List<PersonProperties> MyFollowerList
	{
		get
		{
			if (!IsFollowersDataLoaded(m_ownerProfile.AccountName))
			{
				LoadMyData(PeopleDataTypes.Followers);
			}
			return (List<PersonProperties>)GetPeopleList(m_ownerProfile.AccountName, PeopleDataTypes.Followers);
		}
	}

	internal List<PersonProperties> MyFollowSuggestionList
	{
		get
		{
			if (!IsMyFollowSuggestionsDataLoaded())
			{
				LoadMyData(PeopleDataTypes.FollowSuggestions);
			}
			return (List<PersonProperties>)GetPeopleList(m_ownerProfile.AccountName, PeopleDataTypes.FollowSuggestions);
		}
	}

	internal DateTime MyFollowSuggestionLastUpdateTime
	{
		get
		{
			if (SuggestionLastUpdateTimeOverride == DateTime.MinValue)
			{
				if (!IsMyFollowSuggestionsDataLoaded())
				{
					LoadMyData(PeopleDataTypes.FollowSuggestions);
				}
				if (PeopleDictionary != null && m_userProfileDictionary.ContainsKey(m_ownerProfile.AccountName))
				{
					long recordId = m_userProfileDictionary[m_ownerProfile.AccountName].RecordId;
					if (PeopleDictionary.ContainsKey(recordId))
					{
						return PeopleDictionary[recordId].FollowSuggestionLastUpdated;
					}
				}
			}
			return SuggestionLastUpdateTimeOverride;
		}
		set
		{
			SuggestionLastUpdateTimeOverride = value;
		}
	}

	internal List<UserProfile> MyFollowingProfileList
	{
		get
		{
			if (m_ownerProfile.PrivacyItemLoader.ColleaguesLoaded())
			{
				return (List<UserProfile>)GetMyFollowingList(isProfileList: true);
			}
			if (!IsFollowingDataLoaded(m_ownerProfile.AccountName))
			{
				LoadMyData(PeopleDataTypes.Following);
			}
			return (List<UserProfile>)GetPeopleList(m_ownerProfile.AccountName, PeopleDataTypes.Following, isProfileList: true);
		}
	}

	internal List<UserProfile> MyFollowerProfileList
	{
		get
		{
			if (!IsFollowersDataLoaded(m_ownerProfile.AccountName))
			{
				LoadMyData(PeopleDataTypes.Followers);
			}
			return (List<UserProfile>)GetPeopleList(m_ownerProfile.AccountName, PeopleDataTypes.Followers, isProfileList: true);
		}
	}

	internal List<UserProfile> MyFollowSuggestionProfileList
	{
		get
		{
			if (!IsMyFollowSuggestionsDataLoaded())
			{
				LoadMyData(PeopleDataTypes.FollowSuggestions);
			}
			return (List<UserProfile>)GetPeopleList(m_ownerProfile.AccountName, PeopleDataTypes.FollowSuggestions, isProfileList: true);
		}
	}

	internal static Microsoft.Office.Server.UserProfiles.PeopleData GetPeopleData(UserProfile ownerProfile)
	{
		if (ownerProfile == null)
		{
			throw new ArgumentNullException("ownerProfile", StringResourceManager.GetString("Exception_People_UserProfileNull"));
		}
		return new Microsoft.Office.Server.UserProfiles.PeopleData(ownerProfile);
	}

	internal static Microsoft.Office.Server.UserProfiles.PeopleData GetPeopleData(UserProfile ownerProfile, PeopleDataTypes dataTypes, string accountName, UserProfile accountProfile = null, string colleagueAccountName = null, UserProfile colleagueProfile = null)
	{
		if (ownerProfile == null)
		{
			throw new ArgumentNullException("ownerProfile", StringResourceManager.GetString("Exception_People_UserProfileNull"));
		}
		Microsoft.Office.Server.UserProfiles.PeopleData peopleData = new Microsoft.Office.Server.UserProfiles.PeopleData(ownerProfile);
		peopleData.LoadData(dataTypes, accountName, accountProfile, colleagueAccountName, colleagueProfile);
		return peopleData;
	}

	private PeopleData(UserProfile ownerProfile)
	{
		m_ownerProfile = ownerProfile;
		m_userProfileDictionary = new Dictionary<string, UserProfile>(StringComparer.OrdinalIgnoreCase);
		m_userProfileDictionary[m_ownerProfile.AccountName] = m_ownerProfile;
		PeopleDictionary = null;
		IsFollowingDictionary = null;
	}

	internal void LoadMyData(PeopleDataTypes dataTypes, string colleagueAccountName = null, UserProfile colleagueProfile = null)
	{
		LoadData(dataTypes, m_ownerProfile.AccountName, m_ownerProfile, colleagueAccountName, colleagueProfile);
	}

	internal void LoadData(PeopleDataTypes dataTypes, string accountName, UserProfile accountProfile = null, string colleagueAccountName = null, UserProfile colleagueProfile = null)
	{
		EnsureArguments(accountName, dataTypes, colleagueAccountName);
		if (IsInvalidLoadRequest(dataTypes, accountName, colleagueAccountName))
		{
			return;
		}
		DataItems dataItems = new DataItems();
		if (accountProfile != null)
		{
			if (!m_userProfileDictionary.ContainsKey(accountProfile.AccountName))
			{
				m_userProfileDictionary[accountProfile.AccountName] = accountProfile;
			}
		}
		else if (m_userProfileDictionary.ContainsKey(accountName))
		{
			accountProfile = m_userProfileDictionary[accountName];
		}
		GetDBData(accountName, dataTypes, dataItems, accountProfile, colleagueAccountName, colleagueProfile);
		ProcessData(dataItems, dataTypes, accountName, accountProfile, colleagueAccountName);
	}

	internal bool IsMyFollowingCountLoaded()
	{
		if (PeopleDictionary != null && PeopleDictionary.ContainsKey(m_ownerProfile.RecordId))
		{
			return PeopleDictionary[m_ownerProfile.RecordId].FollowingCount != -1;
		}
		return false;
	}

	internal bool IsMyFollowingDataLoaded()
	{
		return IsFollowingDataLoaded(m_ownerProfile.AccountName);
	}

	internal bool IsMyFollowersDataLoaded()
	{
		return IsFollowersDataLoaded(m_ownerProfile.AccountName);
	}

	internal bool IsMyFollowSuggestionsDataLoaded()
	{
		if (PeopleDictionary != null && m_userProfileDictionary.ContainsKey(m_ownerProfile.AccountName))
		{
			long recordId = m_userProfileDictionary[m_ownerProfile.AccountName].RecordId;
			if (PeopleDictionary.ContainsKey(recordId) && PeopleDictionary[recordId].FollowSuggestionList != null)
			{
				_ = PeopleDictionary[recordId].FollowSuggestionLastUpdated;
				return true;
			}
		}
		return false;
	}

	internal bool IsFollowingDataLoaded(string accountName)
	{
		if (string.IsNullOrWhiteSpace(accountName))
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_People_AccountNameEmptyNull"), "accountName");
		}
		if (PeopleDictionary != null && m_userProfileDictionary.ContainsKey(accountName))
		{
			long recordId = m_userProfileDictionary[accountName].RecordId;
			if (PeopleDictionary.ContainsKey(recordId) && PeopleDictionary[recordId].FollowingList != null)
			{
				return true;
			}
		}
		return false;
	}

	internal bool IsFollowersDataLoaded(string accountName)
	{
		if (string.IsNullOrWhiteSpace(accountName))
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_People_AccountNameEmptyNull"), "accountName");
		}
		if (PeopleDictionary != null && m_userProfileDictionary.ContainsKey(accountName))
		{
			long recordId = m_userProfileDictionary[accountName].RecordId;
			if (PeopleDictionary.ContainsKey(recordId) && PeopleDictionary[recordId].FollowerList != null)
			{
				return true;
			}
		}
		return false;
	}

	internal bool IsFollowRelationDataLoaded(string accountName, string followedAccountName)
	{
		if (string.IsNullOrWhiteSpace(accountName))
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_People_AccountNameEmptyNull"), "accountName");
		}
		if (string.IsNullOrWhiteSpace(followedAccountName))
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_People_FollowedAccountNameEmptyNull"), "followedAccountName");
		}
		if (IsFollowingDictionary != null && IsFollowingDictionary.ContainsKey(accountName) && IsFollowingDictionary[accountName].ContainsKey(followedAccountName))
		{
			return true;
		}
		return IsFollowingDataLoaded(accountName);
	}

	internal bool IsMyFollowRelationDataLoaded(string accountName)
	{
		if (string.IsNullOrWhiteSpace(accountName))
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_People_AccountNameEmptyNull"), "accountName");
		}
		if (!IsFollowRelationDataLoaded(m_ownerProfile.AccountName, accountName))
		{
			return IsFollowRelationDataLoaded(accountName, m_ownerProfile.AccountName);
		}
		return true;
	}

	internal List<PersonProperties> GetFollowingList(string accountName)
	{
		if (string.IsNullOrWhiteSpace(accountName))
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_People_AccountNameEmptyNull"), "accountName");
		}
		if (!IsFollowingDataLoaded(accountName))
		{
			LoadData(PeopleDataTypes.Following, accountName);
		}
		return (List<PersonProperties>)GetPeopleList(accountName, PeopleDataTypes.Following);
	}

	internal List<PersonProperties> GetFollowingList(UserProfile personProfile)
	{
		if (personProfile == null)
		{
			throw new ArgumentNullException("personProfile", StringResourceManager.GetString("Exception_People_UserProfileNull"));
		}
		if (!IsFollowingDataLoaded(personProfile.AccountName))
		{
			LoadData(PeopleDataTypes.Following, personProfile.AccountName, personProfile);
		}
		return (List<PersonProperties>)GetPeopleList(personProfile.AccountName, PeopleDataTypes.Following);
	}

	internal List<PersonProperties> GetFollowerList(string accountName)
	{
		if (string.IsNullOrWhiteSpace(accountName))
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_People_AccountNameEmptyNull"), "accountName");
		}
		if (!IsFollowersDataLoaded(accountName))
		{
			LoadData(PeopleDataTypes.Followers, accountName);
		}
		return (List<PersonProperties>)GetPeopleList(accountName, PeopleDataTypes.Followers);
	}

	internal List<PersonProperties> GetFollowerList(UserProfile personProfile)
	{
		if (personProfile == null)
		{
			throw new ArgumentNullException("personProfile", StringResourceManager.GetString("Exception_People_UserProfileNull"));
		}
		if (!IsFollowersDataLoaded(personProfile.AccountName))
		{
			LoadData(PeopleDataTypes.Followers, personProfile.AccountName, personProfile);
		}
		return (List<PersonProperties>)GetPeopleList(personProfile.AccountName, PeopleDataTypes.Followers);
	}

	internal List<UserProfile> GetFollowingProfileList(string accountName)
	{
		if (string.IsNullOrWhiteSpace(accountName))
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_People_AccountNameEmptyNull"), "accountName");
		}
		if (!IsFollowingDataLoaded(accountName))
		{
			LoadData(PeopleDataTypes.Following, accountName);
		}
		return (List<UserProfile>)GetPeopleList(accountName, PeopleDataTypes.Following, isProfileList: true);
	}

	internal List<UserProfile> GetFollowingProfileList(UserProfile personProfile)
	{
		if (personProfile == null)
		{
			throw new ArgumentNullException("personProfile", StringResourceManager.GetString("Exception_People_UserProfileNull"));
		}
		if (!IsFollowingDataLoaded(personProfile.AccountName))
		{
			LoadData(PeopleDataTypes.Following, personProfile.AccountName, personProfile);
		}
		return (List<UserProfile>)GetPeopleList(personProfile.AccountName, PeopleDataTypes.Following, isProfileList: true);
	}

	internal List<UserProfile> GetFollowerProfileList(string accountName)
	{
		if (string.IsNullOrWhiteSpace(accountName))
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_People_AccountNameEmptyNull"), "accountName");
		}
		if (!IsFollowersDataLoaded(accountName))
		{
			LoadData(PeopleDataTypes.Followers, accountName);
		}
		return (List<UserProfile>)GetPeopleList(accountName, PeopleDataTypes.Followers, isProfileList: true);
	}

	internal List<UserProfile> GetFollowerProfileList(UserProfile personProfile)
	{
		if (personProfile == null)
		{
			throw new ArgumentNullException("personProfile", StringResourceManager.GetString("Exception_People_UserProfileNull"));
		}
		if (!IsFollowersDataLoaded(personProfile.AccountName))
		{
			LoadData(PeopleDataTypes.Followers, personProfile.AccountName, personProfile);
		}
		return (List<UserProfile>)GetPeopleList(personProfile.AccountName, PeopleDataTypes.Followers, isProfileList: true);
	}

	internal bool IsFollowing(string followerAccountName, string followedAccountName)
	{
		if (string.IsNullOrWhiteSpace(followerAccountName))
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_People_FollowerAccountNameEmptyNull"), "followerAccountName");
		}
		if (string.IsNullOrWhiteSpace(followedAccountName))
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_People_FollowedAccountNameEmptyNull"), "followedAccountName");
		}
		if (string.Compare(followerAccountName, followedAccountName, StringComparison.OrdinalIgnoreCase) == 0)
		{
			return false;
		}
		if (string.Compare(followerAccountName, m_ownerProfile.AccountName, StringComparison.OrdinalIgnoreCase) == 0)
		{
			return AmIFollowing(followedAccountName);
		}
		if (!IsFollowRelationDataLoaded(followerAccountName, followedAccountName))
		{
			LoadData(PeopleDataTypes.IsFollowing, followerAccountName, null, followedAccountName);
		}
		return IsFollowingRelation(followerAccountName, followedAccountName);
	}

	internal bool IsFollowing(UserProfile followerProfile, string followedAccountName)
	{
		if (followerProfile == null)
		{
			throw new ArgumentNullException("followerProfile", StringResourceManager.GetString("Exception_People_UserProfileNull"));
		}
		if (string.IsNullOrWhiteSpace(followedAccountName))
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_People_FollowedAccountNameEmptyNull"), "followedAccountName");
		}
		if (string.Compare(followerProfile.AccountName, followedAccountName, StringComparison.OrdinalIgnoreCase) == 0)
		{
			return false;
		}
		if (followerProfile.RecordId == m_ownerProfile.RecordId)
		{
			return AmIFollowing(followedAccountName);
		}
		if (!IsFollowRelationDataLoaded(followerProfile.AccountName, followedAccountName))
		{
			LoadData(PeopleDataTypes.IsFollowing, followerProfile.AccountName, followerProfile, followedAccountName);
		}
		return IsFollowingRelation(followerProfile.AccountName, followedAccountName);
	}

	internal bool AmIFollowing(string accountName)
	{
		if (string.IsNullOrWhiteSpace(accountName))
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_People_AccountNameEmptyNull"), "accountName");
		}
		if (string.Compare(accountName, m_ownerProfile.AccountName, StringComparison.OrdinalIgnoreCase) == 0)
		{
			return false;
		}
		if (m_ownerProfile.PrivacyItemLoader.ColleaguesLoaded())
		{
			return IsFollowingRelation(m_ownerProfile, accountName);
		}
		if (!IsMyFollowRelationDataLoaded(accountName))
		{
			LoadMyData(PeopleDataTypes.IsFollowingAndFollowed, accountName);
		}
		return IsFollowingRelation(m_ownerProfile.AccountName, accountName);
	}

	internal bool AmIFollowing(UserProfile personProfile)
	{
		if (personProfile == null)
		{
			throw new ArgumentNullException("personProfile", StringResourceManager.GetString("Exception_People_UserProfileNull"));
		}
		if (string.Compare(personProfile.AccountName, m_ownerProfile.AccountName, StringComparison.OrdinalIgnoreCase) == 0)
		{
			return false;
		}
		if (IsProfileFollowingDataLoaded(m_ownerProfile))
		{
			return IsFollowingRelation(m_ownerProfile, personProfile.RecordId);
		}
		if (!IsMyFollowRelationDataLoaded(personProfile.AccountName))
		{
			LoadMyData(PeopleDataTypes.IsFollowingAndFollowed, personProfile.AccountName, personProfile);
		}
		return IsFollowingRelation(m_ownerProfile.AccountName, personProfile.AccountName);
	}

	internal bool AmIFollowedBy(string accountName)
	{
		if (string.IsNullOrWhiteSpace(accountName))
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_People_AccountNameEmptyNull"), "accountName");
		}
		if (string.Compare(accountName, m_ownerProfile.AccountName, StringComparison.OrdinalIgnoreCase) == 0)
		{
			return false;
		}
		if (!IsMyFollowRelationDataLoaded(accountName))
		{
			LoadMyData(PeopleDataTypes.IsFollowingAndFollowed, accountName);
		}
		return IsFollowingRelation(accountName, m_ownerProfile.AccountName);
	}

	internal bool AmIFollowedBy(UserProfile personProfile)
	{
		if (personProfile == null)
		{
			throw new ArgumentNullException("personProfile", StringResourceManager.GetString("Exception_People_UserProfileNull"));
		}
		if (string.Compare(personProfile.AccountName, m_ownerProfile.AccountName, StringComparison.OrdinalIgnoreCase) == 0)
		{
			return false;
		}
		if (IsProfileFollowingDataLoaded(personProfile))
		{
			return IsFollowingRelation(personProfile, m_ownerProfile.RecordId);
		}
		if (!IsMyFollowRelationDataLoaded(personProfile.AccountName))
		{
			LoadMyData(PeopleDataTypes.IsFollowingAndFollowed, personProfile.AccountName, personProfile);
		}
		return IsFollowingRelation(personProfile.AccountName, m_ownerProfile.AccountName);
	}

	internal void Clear()
	{
		if (PeopleDictionary != null)
		{
			PeopleDictionary.Clear();
		}
		if (IsFollowingDictionary != null)
		{
			IsFollowingDictionary.Clear();
		}
	}

	private void EnsureArguments(string accountName, PeopleDataTypes dataTypes, string colleagueAccountName)
	{
		if (string.IsNullOrWhiteSpace(accountName))
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_People_AccountNameEmptyNull"), "accountName");
		}
		if ((dataTypes & (PeopleDataTypes.Following | PeopleDataTypes.Followers | PeopleDataTypes.FollowSuggestions | PeopleDataTypes.FollowingCount | PeopleDataTypes.IsFollowing | PeopleDataTypes.IsFollowingAndFollowed)) == 0)
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_People_InvalidPeopleDataType"), "dataTypes");
		}
		if ((dataTypes & (PeopleDataTypes.IsFollowing | PeopleDataTypes.IsFollowingAndFollowed)) != PeopleDataTypes.None && string.IsNullOrWhiteSpace(colleagueAccountName))
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_People_FollowedAccountNameEmptyNull"), "colleagueAccountName");
		}
		if ((dataTypes & (PeopleDataTypes.FollowSuggestions | PeopleDataTypes.FollowingCount | PeopleDataTypes.IsFollowingAndFollowed)) != PeopleDataTypes.None && string.Compare(accountName, m_ownerProfile.AccountName, StringComparison.OrdinalIgnoreCase) != 0)
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_People_PeopleDataTypeInvalidForNonOwner"), "dataTypes");
		}
	}

	private static bool IsInvalidLoadRequest(PeopleDataTypes dataTypes, string accountName, string colleagueAccountName)
	{
		if ((dataTypes & (PeopleDataTypes.IsFollowing | PeopleDataTypes.IsFollowingAndFollowed)) != PeopleDataTypes.None && string.Compare(accountName, colleagueAccountName, StringComparison.OrdinalIgnoreCase) == 0)
		{
			return true;
		}
		return false;
	}

	private object GetPeopleList(string accountName, PeopleDataTypes listType, bool isProfileList = false)
	{
		if (string.IsNullOrWhiteSpace(accountName))
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_People_AccountNameEmptyNull"), "accountName");
		}
		if ((listType & (PeopleDataTypes.Following | PeopleDataTypes.Followers | PeopleDataTypes.FollowSuggestions)) == 0)
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_People_InvalidPeopleDataType"), "listType");
		}
		if (PeopleDictionary != null && m_userProfileDictionary.ContainsKey(accountName))
		{
			long recordId = m_userProfileDictionary[accountName].RecordId;
			if (PeopleDictionary.ContainsKey(recordId))
			{
				if ((listType & PeopleDataTypes.Following) != PeopleDataTypes.None && PeopleDictionary[recordId].FollowingList != null && PeopleDictionary[recordId].FollowingList.Count > 0)
				{
					if (isProfileList)
					{
						return PeopleDictionary[recordId].FollowingProfileList;
					}
					return PeopleDictionary[recordId].FollowingList;
				}
				if ((listType & PeopleDataTypes.Followers) != PeopleDataTypes.None && PeopleDictionary[recordId].FollowerList != null && PeopleDictionary[recordId].FollowerList.Count > 0)
				{
					if (isProfileList)
					{
						return PeopleDictionary[recordId].FollowerProfileList;
					}
					return PeopleDictionary[recordId].FollowerList;
				}
				if ((listType & PeopleDataTypes.FollowSuggestions) != PeopleDataTypes.None && PeopleDictionary[recordId].FollowSuggestionList != null && PeopleDictionary[recordId].FollowSuggestionList.Count > 0)
				{
					if (isProfileList)
					{
						return PeopleDictionary[recordId].FollowSuggestionProfileList;
					}
					return PeopleDictionary[recordId].FollowSuggestionList;
				}
			}
		}
		if (isProfileList)
		{
			return new List<UserProfile>();
		}
		return new List<PersonProperties>();
	}

	private bool IsFollowingRelation(string followerAccountName, string followedAccountName)
	{
		if (IsFollowingDictionary != null && IsFollowingDictionary.ContainsKey(followerAccountName) && IsFollowingDictionary[followerAccountName].ContainsKey(followedAccountName))
		{
			return IsFollowingDictionary[followerAccountName][followedAccountName];
		}
		if (PeopleDictionary != null && m_userProfileDictionary.ContainsKey(followerAccountName))
		{
			long recordId = m_userProfileDictionary[followerAccountName].RecordId;
			if (PeopleDictionary.ContainsKey(recordId) && PeopleDictionary[recordId].FollowingList != null)
			{
				return IsInList(followedAccountName, PeopleDictionary[recordId].FollowingList, (string key, PersonProperties value) => string.Compare(key, value.AccountName, StringComparison.OrdinalIgnoreCase) == 0);
			}
		}
		return false;
	}

	private static bool IsFollowingRelation(UserProfile followerProfile, long recordId)
	{
		List<Microsoft.Office.Server.UserProfiles.ColleagueData> colleagueData = followerProfile.ColleagueData;
		if (colleagueData != null && IsInList(recordId, colleagueData, (long key, Microsoft.Office.Server.UserProfiles.ColleagueData value) => key == value.RecordID))
		{
			return true;
		}
		if (followerProfile.PrivacyItemLoader.ColleagueIDsLoaded())
		{
			List<long> colleagueIDs = followerProfile.PrivacyItemLoader.GetColleagueIDs();
			if (IsInList(recordId, colleagueIDs, (long key, long value) => key == value))
			{
				return true;
			}
		}
		if (followerProfile.PrivacyItemLoader.ColleaguesLoaded())
		{
			List<Colleague> colleagues = followerProfile.PrivacyItemLoader.GetColleagues(Privacy.Private);
			if (IsInList(recordId, colleagues, (long key, Colleague value) => key == value.Profile.RecordId))
			{
				return true;
			}
		}
		return false;
	}

	private static bool IsFollowingRelation(UserProfile followerProfile, string followedAccountName)
	{
		if (followerProfile.PrivacyItemLoader.ColleaguesLoaded())
		{
			List<Colleague> colleagues = followerProfile.PrivacyItemLoader.GetColleagues(Privacy.Private);
			if (IsInList(followedAccountName, colleagues, (string key, Colleague value) => string.Compare(key, value.Profile.AccountName, StringComparison.OrdinalIgnoreCase) == 0))
			{
				return true;
			}
		}
		return false;
	}

	private static bool IsProfileFollowingDataLoaded(UserProfile userProfile)
	{
		if (userProfile.ColleagueData == null && !userProfile.PrivacyItemLoader.ColleaguesLoaded())
		{
			return userProfile.PrivacyItemLoader.ColleagueIDsLoaded();
		}
		return true;
	}

	private static bool IsInList<TKey, TValue>(TKey key, List<TValue> list, IsKeyValueDelegate<TKey, TValue> isKeyValue)
	{
		if (list != null)
		{
			foreach (TValue item in list)
			{
				if (isKeyValue(key, item))
				{
					return true;
				}
			}
		}
		return false;
	}

	private object GetMyFollowingList(bool isProfileList = false)
	{
		if (m_ownerProfile.PrivacyItemLoader.ColleaguesLoaded())
		{
			List<Colleague> colleagues = m_ownerProfile.PrivacyItemLoader.GetColleagues(Privacy.Private);
			if (isProfileList)
			{
				List<UserProfile> list = new List<UserProfile>();
				{
					foreach (Colleague item in colleagues)
					{
						list.Add(item.Profile);
					}
					return list;
				}
			}
			List<PersonProperties> list2 = new List<PersonProperties>();
			{
				foreach (Colleague item2 in colleagues)
				{
					list2.Add(new PersonProperties(item2.Profile, following: true));
				}
				return list2;
			}
		}
		if (isProfileList)
		{
			return new List<UserProfile>();
		}
		return new List<PersonProperties>();
	}

	private void GetDBData(string accountName, PeopleDataTypes dataTypes, DataItems dataItems, UserProfile accountProfile = null, string colleagueAccountName = null, UserProfile colleagueProfile = null)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_ownerProfile.UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_ownerProfile.PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "QuickLinksGetPeopleData");
		sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = m_ownerProfile.PartitionID;
		sqlCommand.Parameters.Add("@ViewerRecordID", SqlDbType.BigInt).Value = m_ownerProfile.RecordId;
		sqlCommand.Parameters.Add("@DataTypes", SqlDbType.Int).Value = (int)dataTypes;
		sqlCommand.Parameters.Add("@AccountName", SqlDbType.NVarChar).Value = accountName;
		sqlCommand.Parameters.Add("@CorrelationID", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		if (accountProfile != null)
		{
			sqlCommand.Parameters.Add("@RecordID", SqlDbType.BigInt).Value = accountProfile.RecordId;
		}
		if (colleagueAccountName != null)
		{
			sqlCommand.Parameters.Add("@ColleagueAccountName", SqlDbType.NVarChar).Value = colleagueAccountName;
		}
		if (colleagueProfile != null)
		{
			sqlCommand.Parameters.Add("@ColleagueRecordID", SqlDbType.NVarChar).Value = colleagueProfile.RecordId;
		}
		using SqlDataReader dataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
		ReadData(dataReader, dataItems, dataTypes, accountProfile);
	}

	private void ReadData(SqlDataReader dataReader, DataItems dataItems, PeopleDataTypes dataTypes, UserProfile personProfile)
	{
		if ((dataTypes & PeopleDataTypes.FollowingCount) != PeopleDataTypes.None && (dataTypes & PeopleDataTypes.IsFollowingAndFollowed) != PeopleDataTypes.None)
		{
			ReadMyFollowingCountAndRelationData(dataReader, dataItems);
		}
		else if ((dataTypes & PeopleDataTypes.FollowingCount) != PeopleDataTypes.None)
		{
			ReadMyFollowingCountData(dataReader, dataItems);
		}
		else if ((dataTypes & PeopleDataTypes.IsFollowingAndFollowed) != PeopleDataTypes.None)
		{
			ReadMyFollowRelationData(dataReader, dataItems);
		}
		if (personProfile == null && (dataTypes & (PeopleDataTypes.Following | PeopleDataTypes.Followers | PeopleDataTypes.IsFollowing)) != PeopleDataTypes.None)
		{
			personProfile = ReadPersonProfile(dataReader, dataItems);
		}
		if ((dataTypes & (PeopleDataTypes.Following | PeopleDataTypes.Followers | PeopleDataTypes.IsFollowing)) != PeopleDataTypes.None)
		{
			ReadOwnerRightsPrivacyPolicy(dataReader, dataItems, personProfile);
		}
		if ((dataTypes & PeopleDataTypes.IsFollowing) != PeopleDataTypes.None)
		{
			ReadIsFollowingData(dataReader, dataItems, personProfile);
		}
		if ((dataTypes & PeopleDataTypes.Following) != PeopleDataTypes.None)
		{
			ReadFollowingData(dataReader, dataItems, personProfile);
		}
		if ((dataTypes & PeopleDataTypes.Followers) != PeopleDataTypes.None)
		{
			ReadFollowersData(dataReader, dataItems, personProfile);
		}
		if ((dataTypes & PeopleDataTypes.FollowSuggestions) != PeopleDataTypes.None)
		{
			ReadFollowSuggestionsData(dataReader, dataItems, personProfile);
		}
	}

	private void ProcessData(DataItems dataItems, PeopleDataTypes dataTypes, string accountName, UserProfile accountProfile, string colleagueAccountName)
	{
		if ((dataTypes & PeopleDataTypes.FollowingCount) != PeopleDataTypes.None)
		{
			GetMyFollowingCount(dataItems);
		}
		if ((dataTypes & PeopleDataTypes.IsFollowingAndFollowed) != PeopleDataTypes.None)
		{
			GetMyFollowRelationData(colleagueAccountName, dataItems);
		}
		if (accountProfile == null && (dataTypes & (PeopleDataTypes.Following | PeopleDataTypes.Followers | PeopleDataTypes.IsFollowing)) != PeopleDataTypes.None)
		{
			accountProfile = GetPersonProfile(accountName, dataItems);
		}
		if ((dataTypes & PeopleDataTypes.IsFollowing) != PeopleDataTypes.None)
		{
			GetIsFollowingData(dataItems, accountProfile, colleagueAccountName);
		}
		if ((dataTypes & PeopleDataTypes.Following) != PeopleDataTypes.None)
		{
			GetFollowingList(dataItems, accountProfile);
		}
		if ((dataTypes & PeopleDataTypes.Followers) != PeopleDataTypes.None)
		{
			GetFollowerList(dataItems, accountProfile);
		}
		if ((dataTypes & PeopleDataTypes.FollowSuggestions) != PeopleDataTypes.None)
		{
			GetMyFollowSuggestionList(dataItems);
		}
	}

	private static UserProfile ReadPersonProfile(SqlDataReader dataReader, DataItems dataItems)
	{
		if (dataReader.Read())
		{
			dataItems.PersonProfile = new UserProfile(new UserProfileManager(), dataReader, shouldCloseReader: false, PeoplePropertyIDs);
			dataReader.NextResult();
			return dataItems.PersonProfile;
		}
		throw new PrivacyItemNotFoundException(StringResourceManager.GetString("Exception_People_LoadingPeopleData"));
	}

	private static void ReadOwnerRightsPrivacyPolicy(SqlDataReader dataReader, DataItems dataItems, UserProfile personProfile)
	{
		ReadPrivacyPolicyData(dataReader, dataItems);
		ReadOwnerRightsData(dataReader, dataItems);
		if (personProfile.ProfileManager.IgnoreUserPrivacy)
		{
			dataItems.OwnerRights = UserProfile.AllViewerRights;
		}
	}

	private void ReadFollowingData(SqlDataReader dataReader, DataItems dataItems, UserProfile personProfile)
	{
		dataItems.FollowingIdList = ReadColleagueIdListData(dataReader);
		dataItems.FollowingProfileList = ReadUserProfileListData(dataReader, personProfile);
		if (personProfile.RecordId != m_ownerProfile.RecordId)
		{
			dataItems.CommonFollowingIdList = ReadColleagueIdListData(dataReader);
		}
	}

	private static void ReadIsFollowingData(SqlDataReader dataReader, DataItems dataItems, UserProfile personProfile)
	{
		dataItems.FollowingProfileList = ReadUserProfileListData(dataReader, personProfile);
	}

	private static void ReadFollowersData(SqlDataReader dataReader, DataItems dataItems, UserProfile personProfile)
	{
		dataItems.FollowerProfileList = ReadUserProfileListData(dataReader, personProfile);
		dataItems.FollowedIdList = ReadColleagueIdListData(dataReader);
	}

	private static void ReadFollowSuggestionsData(SqlDataReader dataReader, DataItems dataItems, UserProfile personProfile)
	{
		List<UserProfile> list = ReadUserProfileListData(dataReader, personProfile);
		List<string> list2 = ReadSuggestedUsersRankingData(dataReader);
		if (list != null && list2 != null && list.Count > 0 && list2.Count > 0)
		{
			IEnumerable<UserProfile> source = from accountName in list2
				join userProfile in list on accountName.ToUpperInvariant() equals userProfile.AccountName.ToUpperInvariant()
				select userProfile;
			dataItems.FollowSuggestionProfileList = source.ToList();
		}
		else
		{
			dataItems.FollowSuggestionProfileList = new List<UserProfile>();
		}
		dataItems.FollowSuggestionLastUpdated = ReadSuggestedUsersLastUpdatedTime(dataReader);
	}

	private static void ReadPrivacyPolicyData(SqlDataReader dataReader, DataItems dataItems)
	{
		if (dataReader.Read())
		{
			dataItems.PrivacyPolicy = new PrivacyPolicyItem(null, dataReader);
			dataReader.NextResult();
			return;
		}
		throw new PrivacyItemNotFoundException(StringResourceManager.GetString("Exception_People_LoadingPeopleData"));
	}

	private static void ReadOwnerRightsData(SqlDataReader dataReader, DataItems dataItems)
	{
		if (dataReader.Read())
		{
			dataItems.OwnerRights = (int)dataReader["ViewerRights"];
			dataReader.NextResult();
			return;
		}
		throw new PrivacyItemNotFoundException(StringResourceManager.GetString("Exception_People_LoadingPeopleData"));
	}

	private static void ReadMyFollowingCountData(SqlDataReader dataReader, DataItems dataItems)
	{
		if (dataReader.Read())
		{
			dataItems.FollowingCount = (int)dataReader["FollowingCount"];
			dataReader.NextResult();
			return;
		}
		throw new PrivacyItemNotFoundException(StringResourceManager.GetString("Exception_People_LoadingPeopleData"));
	}

	private static void ReadMyFollowRelationData(SqlDataReader dataReader, DataItems dataItems)
	{
		if (dataReader.Read())
		{
			dataItems.AmIFollowing = (int)dataReader["IsFollowing"];
			dataItems.AmIFollowedBy = (int)dataReader["IsFollowed"];
			dataReader.NextResult();
			return;
		}
		throw new PrivacyItemNotFoundException(StringResourceManager.GetString("Exception_People_LoadingPeopleData"));
	}

	private static void ReadMyFollowingCountAndRelationData(SqlDataReader dataReader, DataItems dataItems)
	{
		if (dataReader.Read())
		{
			dataItems.FollowingCount = (int)dataReader["FollowingCount"];
			dataItems.AmIFollowing = (int)dataReader["IsFollowing"];
			dataItems.AmIFollowedBy = (int)dataReader["IsFollowed"];
			dataReader.NextResult();
			return;
		}
		throw new PrivacyItemNotFoundException(StringResourceManager.GetString("Exception_People_LoadingPeopleData"));
	}

	private static List<long> ReadColleagueIdListData(SqlDataReader dataReader)
	{
		List<long> list = null;
		if (dataReader.HasRows)
		{
			list = new List<long>();
			while (dataReader.Read())
			{
				list.Add((long)dataReader["ColleagueRecordId"]);
			}
		}
		dataReader.NextResult();
		return list;
	}

	private static List<UserProfile> ReadUserProfileListData(SqlDataReader dataReader, UserProfile personProfile)
	{
		List<UserProfile> list = null;
		if (dataReader.HasRows)
		{
			list = new List<UserProfile>();
			while (dataReader.Read())
			{
				list.Add(new UserProfile(personProfile.UserProfileManager, dataReader, shouldCloseReader: false, PeoplePropertyIDs));
			}
		}
		dataReader.NextResult();
		return list;
	}

	private static List<string> ReadSuggestedUsersRankingData(SqlDataReader dataReader)
	{
		List<string> list = new List<string>();
		if (dataReader.HasRows)
		{
			while (dataReader.Read())
			{
				list.Add((string)dataReader["AccountName"]);
			}
		}
		dataReader.NextResult();
		return list;
	}

	private static DateTime ReadSuggestedUsersLastUpdatedTime(SqlDataReader dataReader)
	{
		DateTime result = DateTime.MinValue;
		if (dataReader.HasRows)
		{
			if (dataReader.Read() && !dataReader["LastUpdatedTime"].Equals(DBNull.Value))
			{
				result = (DateTime)dataReader["LastUpdatedTime"];
			}
		}
		else
		{
			result = DateTime.MaxValue;
		}
		dataReader.NextResult();
		return result;
	}

	private UserProfile GetPersonProfile(string accountName, DataItems dataItems)
	{
		UserProfile userProfile = null;
		if (dataItems.PersonProfile != null)
		{
			m_userProfileDictionary[accountName] = dataItems.PersonProfile;
		}
		if (m_userProfileDictionary.ContainsKey(accountName))
		{
			return m_userProfileDictionary[accountName];
		}
		throw new PrivacyItemNotFoundException(StringResourceManager.GetString("Exception_People_LoadingPeopleData"));
	}

	private List<long> FilterFollowIdList(List<long> followIdList, UserProfile personProfile, int ownerRights, PrivacyPolicyItem privacyPolicy)
	{
		List<long> list = new List<long>();
		bool isPeopleListPublic = personProfile.IsPeopleListPublic;
		long recordId = m_ownerProfile.RecordId;
		foreach (long followId in followIdList)
		{
			Privacy privacy = ((isPeopleListPublic || recordId == followId) ? Privacy.Public : Privacy.Private);
			if (!PrivacyItem.IsItemFilteredOutDueToPrivacy(ownerRights, 16, privacyPolicy, privacy))
			{
				list.Add(followId);
			}
		}
		return list;
	}

	private void GetFollowingList(DataItems dataItems, UserProfile personProfile)
	{
		if ((dataItems.FollowingIdList != null && dataItems.FollowingProfileList == null) || (dataItems.FollowingIdList == null && dataItems.FollowingProfileList != null) || dataItems.PrivacyPolicy == null || dataItems.OwnerRights == 1073741824)
		{
			throw new PrivacyItemDataException(StringResourceManager.GetString("Exception_mylinks_cs30"));
		}
		bool flag = personProfile.RecordId == m_ownerProfile.RecordId;
		long recordId = personProfile.RecordId;
		List<UserProfile> list = new List<UserProfile>();
		List<PersonProperties> list2 = new List<PersonProperties>();
		if (PeopleDictionary == null)
		{
			PeopleDictionary = new Dictionary<long, PersonData>();
		}
		if (!PeopleDictionary.ContainsKey(personProfile.RecordId))
		{
			PeopleDictionary[recordId] = new PersonData();
		}
		if (dataItems.FollowingIdList != null && dataItems.FollowingProfileList != null)
		{
			PrivacyPolicyItem privacyPolicy = dataItems.PrivacyPolicy;
			int ownerRights = dataItems.OwnerRights;
			List<long> followingIdList = dataItems.FollowingIdList;
			List<UserProfile> followingProfileList = dataItems.FollowingProfileList;
			List<long> commonFollowingIdList = dataItems.CommonFollowingIdList;
			List<long> list3 = FilterFollowIdList(followingIdList, personProfile, ownerRights, privacyPolicy);
			List<long> list4 = new List<long>();
			if (!flag && commonFollowingIdList != null)
			{
				list4 = FilterFollowIdList(commonFollowingIdList, personProfile, ownerRights, privacyPolicy);
			}
			foreach (UserProfile item in followingProfileList)
			{
				if (list3.Contains(item.RecordId))
				{
					bool following = flag || list4.Contains(item.RecordId);
					list2.Add(new PersonProperties(item, following));
					list.Add(item);
				}
			}
		}
		PeopleDictionary[recordId].FollowingList = list2;
		PeopleDictionary[recordId].FollowingProfileList = list;
		PeopleDictionary[recordId].FollowingCount = list2.Count;
	}

	private void GetFollowerList(DataItems dataItems, UserProfile personProfile)
	{
		if (dataItems.PrivacyPolicy == null || dataItems.OwnerRights == 1073741824)
		{
			throw new PrivacyItemDataException(StringResourceManager.GetString("Exception_mylinks_cs26"));
		}
		long recordId = personProfile.RecordId;
		List<UserProfile> list = new List<UserProfile>();
		List<PersonProperties> list2 = new List<PersonProperties>();
		if (PeopleDictionary == null)
		{
			PeopleDictionary = new Dictionary<long, PersonData>();
		}
		if (!PeopleDictionary.ContainsKey(personProfile.RecordId))
		{
			PeopleDictionary[recordId] = new PersonData();
		}
		if (dataItems.FollowerProfileList != null)
		{
			PrivacyPolicyItem privacyPolicy = dataItems.PrivacyPolicy;
			int ownerRights = dataItems.OwnerRights;
			List<UserProfile> followerProfileList = dataItems.FollowerProfileList;
			List<long> list3 = new List<long>();
			if (dataItems.FollowedIdList != null)
			{
				list3 = FilterFollowIdList(dataItems.FollowedIdList, personProfile, ownerRights, privacyPolicy);
			}
			bool flag = personProfile.RecordId == m_ownerProfile.RecordId;
			bool isPeopleListPublic = personProfile.IsPeopleListPublic;
			long recordId2 = m_ownerProfile.RecordId;
			foreach (UserProfile item in followerProfileList)
			{
				Privacy privacy = (((isPeopleListPublic && item.IsPeopleListPublic) || flag) ? Privacy.Public : Privacy.Private);
				ownerRights = ((recordId2 != item.RecordId) ? 1 : 31);
				if (!PrivacyItem.IsItemFilteredOutDueToPrivacy(ownerRights, 16, privacyPolicy, privacy))
				{
					list2.Add(new PersonProperties(item, list3.Contains(item.RecordId) ? true : false));
					list.Add(item);
				}
			}
		}
		PeopleDictionary[recordId].FollowerList = list2;
		PeopleDictionary[recordId].FollowerProfileList = list;
	}

	private void GetMyFollowSuggestionList(DataItems dataItems)
	{
		long recordId = m_ownerProfile.RecordId;
		List<UserProfile> list = new List<UserProfile>();
		List<PersonProperties> list2 = new List<PersonProperties>();
		if (PeopleDictionary == null)
		{
			PeopleDictionary = new Dictionary<long, PersonData>();
		}
		if (!PeopleDictionary.ContainsKey(recordId))
		{
			PeopleDictionary[recordId] = new PersonData();
		}
		if (dataItems.FollowSuggestionProfileList != null)
		{
			List<UserProfile> followSuggestionProfileList = dataItems.FollowSuggestionProfileList;
			foreach (UserProfile item in followSuggestionProfileList)
			{
				list2.Add(new PersonProperties(item, following: false));
				list.Add(item);
			}
		}
		PeopleDictionary[recordId].FollowSuggestionList = list2;
		PeopleDictionary[recordId].FollowSuggestionProfileList = list;
		_ = dataItems.FollowSuggestionLastUpdated;
		PeopleDictionary[recordId].FollowSuggestionLastUpdated = dataItems.FollowSuggestionLastUpdated;
	}

	private void GetMyFollowingCount(DataItems dataItems)
	{
		if (dataItems.FollowingCount != -1)
		{
			long recordId = m_ownerProfile.RecordId;
			if (PeopleDictionary == null)
			{
				PeopleDictionary = new Dictionary<long, PersonData>();
			}
			if (!PeopleDictionary.ContainsKey(recordId))
			{
				PeopleDictionary[recordId] = new PersonData();
			}
			PeopleDictionary[recordId].FollowingCount = dataItems.FollowingCount;
		}
	}

	private void GetIsFollowingData(DataItems dataItems, UserProfile personProfile, string followedAccountName)
	{
		if (dataItems.PrivacyPolicy == null || dataItems.OwnerRights == 1073741824)
		{
			throw new PrivacyItemDataException(StringResourceManager.GetString("Exception_mylinks_cs27"));
		}
		if (IsFollowingDictionary == null)
		{
			IsFollowingDictionary = new Dictionary<string, Dictionary<string, bool>>(StringComparer.OrdinalIgnoreCase);
		}
		if (!IsFollowingDictionary.ContainsKey(personProfile.AccountName))
		{
			IsFollowingDictionary[personProfile.AccountName] = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
		}
		if (dataItems.FollowingProfileList == null)
		{
			IsFollowingDictionary[personProfile.AccountName][followedAccountName] = false;
			return;
		}
		PrivacyPolicyItem privacyPolicy = dataItems.PrivacyPolicy;
		int ownerRights = dataItems.OwnerRights;
		UserProfile userProfile = dataItems.FollowingProfileList[0];
		Privacy privacy = ((personProfile.IsPeopleListPublic || m_ownerProfile.RecordId == userProfile.RecordId) ? Privacy.Public : Privacy.Private);
		if (PrivacyItem.IsItemFilteredOutDueToPrivacy(ownerRights, 16, privacyPolicy, privacy))
		{
			IsFollowingDictionary[personProfile.AccountName][followedAccountName] = false;
		}
		else
		{
			IsFollowingDictionary[personProfile.AccountName][followedAccountName] = true;
		}
	}

	private void GetMyFollowRelationData(string accountName, DataItems dataItems)
	{
		if (IsFollowingDictionary == null)
		{
			IsFollowingDictionary = new Dictionary<string, Dictionary<string, bool>>(StringComparer.OrdinalIgnoreCase);
		}
		if (dataItems.AmIFollowing != -1)
		{
			if (!IsFollowingDictionary.ContainsKey(m_ownerProfile.AccountName))
			{
				IsFollowingDictionary[m_ownerProfile.AccountName] = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
			}
			if (dataItems.AmIFollowing != 0)
			{
				IsFollowingDictionary[m_ownerProfile.AccountName][accountName] = true;
			}
			else
			{
				IsFollowingDictionary[m_ownerProfile.AccountName][accountName] = false;
			}
		}
		if (dataItems.AmIFollowedBy != -1)
		{
			if (!IsFollowingDictionary.ContainsKey(accountName))
			{
				IsFollowingDictionary[accountName] = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
			}
			if (dataItems.AmIFollowedBy != 0)
			{
				IsFollowingDictionary[accountName][m_ownerProfile.AccountName] = true;
			}
			else
			{
				IsFollowingDictionary[accountName][m_ownerProfile.AccountName] = false;
			}
		}
	}
}
