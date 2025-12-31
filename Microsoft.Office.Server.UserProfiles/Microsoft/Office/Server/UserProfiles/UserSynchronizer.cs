using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Text.RegularExpressions;
using System.Threading;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal class UserSynchronizer
{
	internal const string profileSchemaVersionKey = "profileSchemaVersion";

	private const int k_WSSBatchSize = 100;

	internal const int k_SystemAccountID = 1073741823;

	private SPSite m_site;

	private Microsoft.Office.Server.UserProfiles.LogObj m_logObj;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_userProfileApplicationProxy;

	private WSSSyncUsageEntry m_usage;

	private Microsoft.Office.Server.UserProfiles.SyncType m_syncType;

	private SPWeb m_rootWeb;

	private SPList m_listUsers;

	private SPWeb RootWeb
	{
		get
		{
			if (m_rootWeb == null)
			{
				m_rootWeb = m_site.RootWeb;
			}
			return m_rootWeb;
		}
	}

	private SPList UserList
	{
		get
		{
			if (m_listUsers == null)
			{
				m_listUsers = RootWeb.SiteUserInfoList;
			}
			return m_listUsers;
		}
	}

	internal UserProfileManager UserProfileManager
	{
		get
		{
			SPServiceContext context = SPServiceContext.GetContext(m_site);
			return new UserProfileManager(context);
		}
	}

	internal UserSynchronizer(SPSite site, Microsoft.Office.Server.UserProfiles.LogObj logObj, Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, WSSSyncUsageEntry usage, Microsoft.Office.Server.UserProfiles.SyncType syncType)
	{
		m_site = site;
		m_logObj = logObj;
		m_userProfileApplicationProxy = proxy;
		m_usage = usage;
		m_syncType = syncType;
	}

	internal void SynchFull()
	{
		ULS.SendTraceTag(791522u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog(m_site, "First time synchronizing site - getting users to synch"));
		PushSchemaToList();
		Microsoft.Office.Server.UserProfiles.SynchCollection<SPUser, SPList> synchUsers = new Microsoft.Office.Server.UserProfiles.SynchCollection<SPUser, SPList>(SynchProfilesToList, UserList, 500);
		SPContentTypeId personContentTypeId = UserList.ContentTypes["Person"].Id;
		ContentIterator contentIterator = new ContentIterator();
		contentIterator.ProcessListItems(UserList, delegate(SPListItem item)
		{
			if ((m_userProfileApplicationProxy.IgnoreIsActiveFlag || (item["IsActive"] != null && (bool)item["IsActive"])) && item.ContentTypeId.Equals(personContentTypeId))
			{
				SPUser realUser = GetRealUser(RootWeb.SiteUsers, item.ID);
				if (realUser == null)
				{
					if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose))
					{
						ULS.SendTraceTag(791523u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "{0}", m_logObj.FormattedLog("Failed to get RealUser for id={0}.", item.ID));
					}
				}
				else
				{
					if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose))
					{
						ULS.SendTraceTag(791552u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "{0}", m_logObj.FormattedLog("Adding user {0}", realUser.LoginName));
					}
					synchUsers.Add(realUser);
				}
			}
		}, delegate(SPListItem item, Exception e)
		{
			if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose))
			{
				ULS.SendTraceTag(791553u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Failure iterating through list items in user info list: {0}", e.ToString());
			}
			return true;
		});
		synchUsers.FlushAdds();
	}

	internal static IList<UserProfile> GetChangedProfiles(bool useChangeLog, DateTime lastSyncTime, long lastRecordId, Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, Guid partitionID, out DateTime currentSyncTime, out long currentRecordId, Microsoft.Office.Server.UserProfiles.SyncType syncType, List<Regex> excludedAccountsRegex, Microsoft.Office.Server.UserProfiles.LogObj logObj)
	{
		string commandText = ((syncType == Microsoft.Office.Server.UserProfiles.SyncType.LanguageAndRegion) ? "profilesynch_US_GetChangedLanguageAndRegionProfiles" : "profilesynch_US_GetChangedProfiles");
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = proxy.GetProfileDatabaseSqlSession(partitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, commandText);
		sqlCommand.CommandTimeout = 600;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.ReturnValue;
		SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@UseChangeLog", SqlDbType.Bit);
		sqlParameter2.Value = useChangeLog;
		SqlParameter sqlParameter3 = sqlCommand.Parameters.Add("@Top", SqlDbType.Int);
		sqlParameter3.Value = proxy.WSSProfileBatchSize;
		SqlParameter sqlParameter4 = sqlCommand.Parameters.Add("@CurrentSyncTime", SqlDbType.DateTime);
		sqlParameter4.Direction = ParameterDirection.Output;
		SqlParameter sqlParameter5 = sqlCommand.Parameters.Add("@CurrentRecordId", SqlDbType.BigInt);
		sqlParameter5.Direction = ParameterDirection.Output;
		if (lastSyncTime != DateTime.MinValue)
		{
			SqlParameter sqlParameter6 = sqlCommand.Parameters.Add("@LastSyncTime", SqlDbType.DateTime);
			sqlParameter6.Value = lastSyncTime;
		}
		SqlParameter sqlParameter7 = sqlCommand.Parameters.Add("@LastRecordId", SqlDbType.BigInt);
		sqlParameter7.Value = lastRecordId;
		SqlParameter sqlParameter8 = sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier);
		sqlParameter8.Value = partitionID;
		IList<UserProfile> result = null;
		using (SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
		{
			result = ((!sqlDataReader.Read()) ? new List<UserProfile>() : ProfilesFromDataReader(sqlDataReader, proxy, partitionID, excludedAccountsRegex, logObj).Values);
		}
		currentSyncTime = ((sqlParameter4.Value == null) ? DateTime.MinValue : ((DateTime)sqlParameter4.Value));
		currentRecordId = ((sqlParameter5.Value == null) ? 0 : ((long)sqlParameter5.Value));
		return result;
	}

	private void SynchProfilesToList(SPUser[] rguser, int nSIDs, object objTarget)
	{
		if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose))
		{
			ULS.SendTraceTag(791556u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "{0}", m_logObj.FormattedLog("Synching {0} users to list", nSIDs));
		}
		List<byte[]> list = new List<byte[]>();
		Dictionary<string, int> dictionary = new Dictionary<string, int>();
		SortedList<int, UserProfile> sortedList = new SortedList<int, UserProfile>();
		ULS.SendTraceTag(791557u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "{0}", m_logObj.FormattedLog("Pushing {0} profiles", rguser.Length.ToString(CultureInfo.InvariantCulture)));
		bool useClaimsAuthentication = m_site.WebApplication.UseClaimsAuthentication;
		using (SPClaimsOperationContextScope.Create(SPClaimsOperationContext.CreateFromSite(m_site), ExpFeatureId.UserProfileSPClaimsOperationContextScope))
		{
			foreach (SPUser sPUser in rguser)
			{
				if (sPUser == null)
				{
					continue;
				}
				bool flag = !string.IsNullOrEmpty(SPUtility.GetProviderName(sPUser.LoginName));
				if (flag != useClaimsAuthentication)
				{
					ULS.SendTraceTag(2471105u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "User skipped due to authentication type mismatch: {0}", sPUser.LoginName);
					continue;
				}
				byte[] sidParamValue = Microsoft.Office.Server.UserProfiles.SynchSPs.GetSidParamValue(sPUser);
				string key = Convert.ToBase64String(sidParamValue);
				if (!dictionary.ContainsKey(key))
				{
					list.Add(sidParamValue);
					dictionary.Add(key, sPUser.ID);
				}
				else
				{
					ULS.SendTraceTag(1714002u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "User appears multiple time in site's user info list: {0}", sPUser.LoginName);
				}
			}
		}
		long lFailedCount = 0L;
		List<UserProfile> bulkUserProfilesBySID = Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserProfilesBySID(UserProfileManager, list, includeNullsForUnresolvableUsers: false, ref lFailedCount);
		ULS.SendTraceTag(791558u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "{0}", m_logObj.FormattedLog("Loaded {0} profiles", bulkUserProfilesBySID.Count.ToString(CultureInfo.InvariantCulture)));
		foreach (UserProfile item in bulkUserProfilesBySID)
		{
			string key2 = Convert.ToBase64String(item.SID());
			if (dictionary.ContainsKey(key2) && !sortedList.ContainsKey(dictionary[key2]))
			{
				sortedList.Add(dictionary[key2], item);
			}
		}
		Microsoft.Office.Server.UserProfiles.ProfileCopier profileCopier = new Microsoft.Office.Server.UserProfiles.ProfileCopier(m_logObj, m_syncType);
		if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose))
		{
			ULS.SendTraceTag(791559u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "{0}", m_logObj.FormattedLog("Successfully requested synching of {0} users", nSIDs));
		}
		profileCopier.Copy(m_site, sortedList, objTarget as SPList, m_userProfileApplicationProxy, m_usage, null, null);
		profileCopier.ThrowOnAllFailed();
	}

	private void PushSchemaToList()
	{
		if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium))
		{
			ULS.SendTraceTag(791560u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog("push schema into list"));
		}
		Microsoft.Office.Server.UserProfiles.PropMigrationDataCollection propMigrationDataCollection = Microsoft.Office.Server.UserProfiles.PropMigrationDataCollection.CreatePropMigrationData(UserProfileManager);
		CultureInfo cultureInfo = null;
		checked
		{
			if (Thread.CurrentThread.CurrentUICulture.LCID != RootWeb.Language)
			{
				cultureInfo = Thread.CurrentThread.CurrentUICulture;
				Thread.CurrentThread.CurrentUICulture = new CultureInfo((int)RootWeb.Language);
			}
			try
			{
				foreach (Microsoft.Office.Server.UserProfiles.PropMigrationData item in propMigrationDataCollection)
				{
					SPField fieldFromUserInfoList = GetFieldFromUserInfoList(item.Prop.Name);
					if (fieldFromUserInfoList == null)
					{
						AddFieldToUserInfoList(item.Prop.Name, item.WSSFieldType);
						fieldFromUserInfoList = GetFieldFromUserInfoList(item.Prop.Name);
						if (fieldFromUserInfoList == null)
						{
							ULS.SendTraceTag(791561u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}", m_logObj.FormattedLog("No field was created for profile prop {0} when schema was pushed.", item.Prop.Name));
							continue;
						}
						ULS.PerfmonInstanceEvent(m_logObj.PerfmonInstanceHandle, PCID.WssSynchColumnsCreated);
					}
					string text = item.WSSDisplayName[(int)RootWeb.Language];
					if (text == null)
					{
						text = item.WSSDisplayNameDefaultLanguage;
					}
					fieldFromUserInfoList.Title = text;
					foreach (SPLanguage globalInstalledLanguage in SPLanguageSettings.GetGlobalInstalledLanguages(RootWeb.Site.CompatibilityLevel))
					{
						int lCID = globalInstalledLanguage.LCID;
						CultureInfo cultureInfo2 = new CultureInfo(lCID);
						string text2 = item.WSSDisplayName[lCID];
						if (!string.IsNullOrEmpty(text2))
						{
							string valueForUICulture = fieldFromUserInfoList.TitleResource.GetValueForUICulture(cultureInfo2);
							if (valueForUICulture != text2)
							{
								fieldFromUserInfoList.TitleResource.SetValueForUICulture(cultureInfo2, text2);
							}
						}
					}
					fieldFromUserInfoList.ReadOnlyField = true;
					fieldFromUserInfoList.ShowInDisplayForm = true;
					if (fieldFromUserInfoList.Type != item.WSSFieldType)
					{
						if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose))
						{
							ULS.SendTraceTag(791563u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "{0}", m_logObj.FormattedLog("SPS Field '{0}' of SPS profile type '{1}' expects to map to WSS type '{2}' but instead WSS type '{3}' was used (WSS internal name is {4}).  Will not adjust the type.", item.Prop.Name, item.Prop.Type, item.WSSFieldType, fieldFromUserInfoList.Type, fieldFromUserInfoList.InternalName));
						}
					}
					else
					{
						if ((item.Flags & Microsoft.Office.Server.UserProfiles.PropMigrationData.EPropertyFlags.DateOnly) != Microsoft.Office.Server.UserProfiles.PropMigrationData.EPropertyFlags.Empty)
						{
							SPFieldDateTime sPFieldDateTime = (SPFieldDateTime)fieldFromUserInfoList;
							sPFieldDateTime.DisplayFormat = SPDateTimeFieldFormatType.DateOnly;
						}
						if ((item.Flags & Microsoft.Office.Server.UserProfiles.PropMigrationData.EPropertyFlags.RichText) != Microsoft.Office.Server.UserProfiles.PropMigrationData.EPropertyFlags.Empty)
						{
							SPFieldMultiLineText sPFieldMultiLineText = (SPFieldMultiLineText)fieldFromUserInfoList;
							sPFieldMultiLineText.RichText = true;
						}
					}
					if (PropertyConstants.IsOOBPhone(item.Prop.SubtypeProperty))
					{
						fieldFromUserInfoList.Direction = "ltr";
					}
					fieldFromUserInfoList.Update();
				}
			}
			finally
			{
				if (cultureInfo != null)
				{
					Thread.CurrentThread.CurrentUICulture = cultureInfo;
				}
			}
			SPWeb rootWeb = m_site.RootWeb;
			if (rootWeb.Properties.ContainsKey("profileSchemaVersion"))
			{
				if (!rootWeb.Properties["profileSchemaVersion"].Equals(propMigrationDataCollection.SchemaVersion.ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal))
				{
					rootWeb.Properties["profileSchemaVersion"] = propMigrationDataCollection.SchemaVersion.ToString(CultureInfo.InvariantCulture);
					rootWeb.Properties.Update();
				}
			}
			else
			{
				rootWeb.Properties.Add("profileSchemaVersion", propMigrationDataCollection.SchemaVersion.ToString(CultureInfo.InvariantCulture));
				rootWeb.Properties.Update();
			}
		}
	}

	private static string GetPrimaryUserInfoListFieldNameFromPropertyName(string profilePropertyName)
	{
		switch (profilePropertyName)
		{
		case "PreferredName":
			return "Title";
		case "Title":
			return "JobTitle";
		case "PictureURL":
			return "Picture";
		case "AboutMe":
			return "Notes";
		case "WorkEmail":
			return "EMail";
		case "SPS-SipAddress":
			return "SipAddress";
		case "CellPhone":
			return "MobilePhone";
		default:
			if (profilePropertyName.StartsWith("SPS-", StringComparison.Ordinal))
			{
				profilePropertyName = "SPS" + profilePropertyName.Remove(0, "SPS-".Length);
			}
			return profilePropertyName.Replace("+", "_a").Replace("-", "_s").Replace(".", "_p");
		}
	}

	internal static SPField GetFieldFromUserInfoList(SPList userList, string strProfilePropName)
	{
		SPField sPField = null;
		string primaryUserInfoListFieldNameFromPropertyName = GetPrimaryUserInfoListFieldNameFromPropertyName(strProfilePropName);
		try
		{
			sPField = userList.Fields.GetFieldByInternalName(primaryUserInfoListFieldNameFromPropertyName);
		}
		catch (ArgumentException)
		{
		}
		if (sPField == null)
		{
			try
			{
				string strName = EncodeInternalNameForWSS(primaryUserInfoListFieldNameFromPropertyName);
				sPField = userList.Fields.GetFieldByInternalName(strName);
			}
			catch (ArgumentException)
			{
			}
		}
		return sPField;
	}

	private SPField GetFieldFromUserInfoList(string strWSSInternalName)
	{
		return GetFieldFromUserInfoList(UserList, strWSSInternalName);
	}

	private bool TryAddFieldToUserInfoListWithInternalName(string strWSSInternalName, SPFieldType fieldType)
	{
		string text = UserList.Fields.Add(strWSSInternalName, fieldType, bRequired: false);
		if (!string.Equals(text, strWSSInternalName, StringComparison.Ordinal))
		{
			UserList.Fields.Delete(text);
			return false;
		}
		return true;
	}

	private void AddFieldToUserInfoList(string strProfilePropName, SPFieldType fieldType)
	{
		string primaryUserInfoListFieldNameFromPropertyName = GetPrimaryUserInfoListFieldNameFromPropertyName(strProfilePropName);
		if (!TryAddFieldToUserInfoListWithInternalName(primaryUserInfoListFieldNameFromPropertyName, fieldType))
		{
			string strWSSInternalName = EncodeInternalNameForWSS(primaryUserInfoListFieldNameFromPropertyName);
			if (!TryAddFieldToUserInfoListWithInternalName(strWSSInternalName, fieldType))
			{
				throw new Microsoft.Office.Server.UserProfiles.ProfileSynchronizationInternalException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_WSSSynchJob_cs4"), new object[1] { strProfilePropName }));
			}
		}
	}

	private static string EncodeInternalNameForWSS(string strName)
	{
		return "SyncProp_" + strName;
	}

	internal static SortedList<int, UserProfile> ProfilesFromDataReader(SqlDataReader dr, Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, Guid partitionID, List<Regex> excludedAccountsRegex, Microsoft.Office.Server.UserProfiles.LogObj logObj)
	{
		SortedList<int, UserProfile> sortedList = new SortedList<int, UserProfile>();
		UserProfileManager objManager = new UserProfileManager(proxy, partitionID);
		while (!dr.IsClosed)
		{
			UserProfile userProfile = new UserProfile(objManager, dr);
			bool flag = false;
			if (excludedAccountsRegex != null && excludedAccountsRegex.Count > 0)
			{
				foreach (Regex item in excludedAccountsRegex)
				{
					Match match = item.Match(userProfile.AccountName);
					if (match.Success)
					{
						ULS.SendTraceTag(2471074u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", logObj.FormattedLog("Skipping account '{0}' which matched regular expression '{1}'", userProfile.AccountName, item.ToString()));
						flag = true;
						break;
					}
				}
			}
			if (!flag)
			{
				sortedList.Add(Convert.ToInt32(userProfile.RecordId), userProfile);
			}
		}
		return sortedList;
	}

	internal static SPUser GetRealUser(SPUserCollection uc, int nID)
	{
		if (nID == 1073741823)
		{
			return null;
		}
		SPUser sPUser = null;
		try
		{
			sPUser = uc.GetByID(nID);
		}
		catch (SPException)
		{
			return null;
		}
		return GetRealUser(sPUser);
	}

	internal static SPUser GetRealUser(SPUser user)
	{
		if (user.IsDomainGroup || user.ID == 1073741823 || string.IsNullOrEmpty(user.LoginName))
		{
			return null;
		}
		return user;
	}
}
