using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles.Cache;

namespace Microsoft.Office.Server.UserProfiles;

internal class UserProfileCache
{
	internal static List<UserProfile> GetBulkUserProfiles(UserProfileManager objManager, List<long> recordIdList, bool includeNullsForUnresolvableUsers, ref long lFailedCount)
	{
		if (objManager == null)
		{
			throw new ArgumentException("objManager");
		}
		if (recordIdList == null)
		{
			throw new ArgumentException("recordIdList");
		}
		return GetBulkUserProfiles(objManager, "RecordID", recordIdList, includeNullsForUnresolvableUsers, ref lFailedCount);
	}

	internal static List<Microsoft.Office.Server.UserProfiles.Cache.UserData> GetBulkUserData(UserProfileManager objManager, List<long> recordIdList)
	{
		if (objManager == null)
		{
			throw new ArgumentException("objManager");
		}
		if (recordIdList == null)
		{
			throw new ArgumentException("recordIdList");
		}
		return GetBulkUserData(objManager, "RecordID", recordIdList);
	}

	internal static List<UserProfile> GetBulkUserProfilesByAccount(UserProfileManager objManager, List<string> accountList, bool includeNullsForUnresolvableUsers, ref long lFailedCount)
	{
		if (objManager == null)
		{
			throw new ArgumentException("objManager");
		}
		if (accountList == null)
		{
			throw new ArgumentException("accountList");
		}
		return GetBulkUserProfiles(objManager, "NTName", accountList, includeNullsForUnresolvableUsers, ref lFailedCount);
	}

	internal static List<Microsoft.Office.Server.UserProfiles.Cache.UserData> GetBulkUserDataByAccount(UserProfileManager objManager, List<string> accountList)
	{
		if (objManager == null)
		{
			throw new ArgumentException("objManager");
		}
		if (accountList == null)
		{
			throw new ArgumentException("accountList");
		}
		return GetBulkUserData(objManager, "NTName", accountList);
	}

	internal static List<UserProfile> GetBulkUserProfilesByEmail(UserProfileManager objManager, List<string> emailList, bool includeNullsForUnresolvableUsers, ref long lFailedCount)
	{
		if (objManager == null)
		{
			throw new ArgumentException("objManager");
		}
		if (emailList == null)
		{
			throw new ArgumentException("emailList");
		}
		return GetBulkUserProfiles(objManager, "Email", emailList, includeNullsForUnresolvableUsers, ref lFailedCount);
	}

	internal static List<Microsoft.Office.Server.UserProfiles.Cache.UserData> GetBulkUserDataByEmail(UserProfileManager objManager, List<string> emailList)
	{
		if (objManager == null)
		{
			throw new ArgumentException("objManager");
		}
		if (emailList == null)
		{
			throw new ArgumentException("emailList");
		}
		return GetBulkUserData(objManager, "Email", emailList);
	}

	internal static List<UserProfile> GetBulkUserProfiles(UserProfileManager objManager, List<Guid> userIdList, bool includeNullsForUnresolvableUsers, ref long lFailedCount)
	{
		if (objManager == null)
		{
			throw new ArgumentException("objManager");
		}
		if (userIdList == null)
		{
			throw new ArgumentException("userIdList");
		}
		return GetBulkUserProfiles(objManager, "UserID", userIdList, includeNullsForUnresolvableUsers, ref lFailedCount);
	}

	internal static List<Microsoft.Office.Server.UserProfiles.Cache.UserData> GetBulkUserDataBySID(UserProfileManager objManager, List<byte[]> sidList)
	{
		if (objManager == null)
		{
			throw new ArgumentNullException("objManager");
		}
		if (sidList == null)
		{
			throw new ArgumentNullException("sidList");
		}
		return GetBulkUserData(objManager, "SID", sidList);
	}

	internal static List<UserProfile> GetBulkUserProfilesBySID(UserProfileManager objManager, List<byte[]> sidList, bool includeNullsForUnresolvableUsers, ref long lFailedCount)
	{
		if (objManager == null)
		{
			throw new ArgumentNullException("objManager");
		}
		if (sidList == null)
		{
			throw new ArgumentNullException("sidList");
		}
		return GetBulkUserProfiles(objManager, "SID", sidList, includeNullsForUnresolvableUsers, ref lFailedCount);
	}

	private static List<UserProfile> GetBulkUserProfiles(UserProfileManager objManager, string searchColumn, IList searchList, bool includeNullsForUnresolvableUsers, ref long lFailedCount)
	{
		if (objManager == null)
		{
			throw new ArgumentException("objManager");
		}
		if (searchList == null || string.IsNullOrEmpty(searchColumn))
		{
			throw new ArgumentException("searchList or searchColumn");
		}
		if (searchList.Count == 0)
		{
			return new List<UserProfile>();
		}
		List<Microsoft.Office.Server.UserProfiles.Cache.UserData> bulkUserData = GetBulkUserData(objManager, searchColumn, searchList);
		if (searchList.Count != bulkUserData.Count)
		{
			ULS.SendTraceTag(1668970549u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileManager.GetBulkUserProfiles() Service returned invalid number of Users' Data");
			throw new InvalidOperationException();
		}
		List<UserProfile> list = new List<UserProfile>(bulkUserData.Count);
		lFailedCount = 0L;
		checked
		{
			foreach (Microsoft.Office.Server.UserProfiles.Cache.UserData item2 in bulkUserData)
			{
				UserProfile item = null;
				if (item2 == null)
				{
					lFailedCount++;
					if (!includeNullsForUnresolvableUsers)
					{
						continue;
					}
				}
				else
				{
					item = new UserProfile(objManager, item2);
				}
				list.Add(item);
			}
			if (lFailedCount > 0)
			{
				ULS.SendTraceTag(1668970550u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfileManager.GetBulkUserProfiles() Failed to retrieve profile of {0} users", lFailedCount);
			}
			return list;
		}
	}

	private static List<Microsoft.Office.Server.UserProfiles.Cache.UserData> GetBulkUserData(UserProfileManager objManager, string searchColumn, IList searchList)
	{
		if (objManager == null)
		{
			throw new ArgumentException("objManager");
		}
		if (searchList == null || string.IsNullOrEmpty(searchColumn))
		{
			throw new ArgumentException("searchList or searchColumn");
		}
		if (searchList.Count == 0)
		{
			return new List<Microsoft.Office.Server.UserProfiles.Cache.UserData>();
		}
		Microsoft.Office.Server.UserProfiles.Cache.UserSearchCriteria searchCriteria = new Microsoft.Office.Server.UserProfiles.Cache.UserSearchCriteria(searchColumn, objManager.PartitionID, ULS.CorrelationGet(), searchList);
		List<Microsoft.Office.Server.UserProfiles.Cache.UserData> list = null;
		try
		{
			using Microsoft.Office.Server.UserProfiles.ProfileDBCacheServiceClient profileDBCacheServiceClient = objManager.UserProfileApplicationProxy.GetProfileDBCacheServiceClient();
			list = profileDBCacheServiceClient.GetUserData(searchCriteria);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2430819u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileManager.GetBulkUserData() Exception: {0}", ex);
			throw;
		}
		if (searchList.Count != list.Count)
		{
			ULS.SendTraceTag(2430848u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileManager.GetBulkUserData() Service returned invalid number of Users' Data");
			throw new InvalidOperationException();
		}
		return list;
	}

	internal static UserProfile GetUserProfile(UserProfileManager objManager, long? recordId, Guid gAcct, string strAcct, byte[] bSid, string strEmail, bool doNotResolveToMasterAccount)
	{
		Microsoft.Office.Server.UserProfiles.Cache.UserData userData = GetUserData(objManager, recordId, gAcct, strAcct, bSid, strEmail, doNotResolveToMasterAccount);
		return new UserProfile(objManager, userData);
	}

	internal static Microsoft.Office.Server.UserProfiles.Cache.UserData GetUserData(UserProfileManager objManager, long? recordId, Guid gAcct, string strAcct, byte[] bSid, string strEmail, bool doNotResolveToMasterAccount)
	{
		if (objManager == null)
		{
			throw new ArgumentException("objManager");
		}
		Microsoft.Office.Server.UserProfiles.Cache.UserSearchCriteria userSearchCriteria = null;
		List<Microsoft.Office.Server.UserProfiles.Cache.UserData> list = null;
		if (recordId.HasValue)
		{
			List<long> list2 = new List<long>(1);
			list2.Add(recordId.Value);
			userSearchCriteria = new Microsoft.Office.Server.UserProfiles.Cache.UserSearchCriteria("RecordID", objManager.PartitionID, ULS.CorrelationGet(), list2);
		}
		else if (gAcct != Guid.Empty)
		{
			List<Guid> list3 = new List<Guid>(1);
			list3.Add(gAcct);
			userSearchCriteria = new Microsoft.Office.Server.UserProfiles.Cache.UserSearchCriteria("UserID", objManager.PartitionID, ULS.CorrelationGet(), list3);
		}
		else if (!string.IsNullOrEmpty(strAcct))
		{
			List<string> list4 = new List<string>(1);
			list4.Add(strAcct);
			userSearchCriteria = new Microsoft.Office.Server.UserProfiles.Cache.UserSearchCriteria("NTName", objManager.PartitionID, ULS.CorrelationGet(), list4);
		}
		else if (bSid != null)
		{
			List<byte[]> list5 = new List<byte[]>(1);
			list5.Add(bSid);
			userSearchCriteria = new Microsoft.Office.Server.UserProfiles.Cache.UserSearchCriteria("SID", objManager.PartitionID, ULS.CorrelationGet(), list5);
		}
		else
		{
			if (string.IsNullOrEmpty(strEmail))
			{
				throw new UserNotFoundException(StringResourceManager.GetString("Exception_UserProfile_cs8"));
			}
			List<string> list6 = new List<string>();
			list6.Add(strEmail);
			userSearchCriteria = new Microsoft.Office.Server.UserProfiles.Cache.UserSearchCriteria("Email", objManager.PartitionID, ULS.CorrelationGet(), list6);
		}
		userSearchCriteria.AllowAlternateAccountName = doNotResolveToMasterAccount;
		try
		{
			using Microsoft.Office.Server.UserProfiles.ProfileDBCacheServiceClient profileDBCacheServiceClient = objManager.UserProfileApplicationProxy.GetProfileDBCacheServiceClient();
			list = profileDBCacheServiceClient.GetUserData(userSearchCriteria);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1668970551u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.RetrieveUser() Exception: {0}", ex);
			throw;
		}
		if (list == null || list.Count < 1 || list[0] == null)
		{
			throw new UserNotFoundException(StringResourceManager.GetString("Exception_UserProfile_cs9"));
		}
		return list[0];
	}

	internal static UserProfile GetUserProfile(UserProfileManager objManager, Guid userId)
	{
		if (objManager == null)
		{
			throw new ArgumentException("objManager");
		}
		if (userId.Equals(Guid.Empty))
		{
			throw new ArgumentException("userId");
		}
		return GetUserProfile(objManager, null, userId, null, null, null, doNotResolveToMasterAccount: true);
	}

	internal static UserProfile GetUserProfileByEmail(UserProfileManager objManager, string email)
	{
		if (objManager == null)
		{
			throw new ArgumentException("objManager");
		}
		if (string.IsNullOrEmpty(email))
		{
			throw new ArgumentException("email");
		}
		return GetUserProfile(objManager, null, Guid.Empty, null, null, email, doNotResolveToMasterAccount: true);
	}

	internal static UserProfile GetUserProfileByAccount(UserProfileManager objManager, string accountName)
	{
		if (objManager == null)
		{
			throw new ArgumentException("objManager");
		}
		if (string.IsNullOrEmpty(accountName))
		{
			throw new ArgumentException("accountName");
		}
		return GetUserProfile(objManager, null, Guid.Empty, accountName, null, null, doNotResolveToMasterAccount: true);
	}
}
