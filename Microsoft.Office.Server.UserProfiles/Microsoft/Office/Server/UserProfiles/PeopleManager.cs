using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Data;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

[ClientCallableType(ServerTypeId = "CF560D69-0FDB-4489-A216-B6B47ADF8EF8")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class PeopleManager
{
	private UserProfile m_viewerProfile;

	private Microsoft.Office.Server.UserProfiles.PeopleData m_peopleData;

	private bool? m_ProfileProperyWritesEnabled;

	public int MyFollowingCount
	{
		get
		{
			try
			{
				using (new SPMonitoredScope("PeopleManager.MyFollowingCount"))
				{
					return MyPeopleData.MyFollowingCount;
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2480192u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.MyFollowingCount:Exception:{0}", ex.ToString());
				throw;
			}
		}
	}

	[ClientCallable]
	public bool IsMyPeopleListPublic
	{
		get
		{
			try
			{
				return m_viewerProfile.IsPeopleListPublic;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2480193u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.IsMyPeopleListPublic:Exception:{0}", ex.ToString());
				throw;
			}
		}
	}

	[ClientCallable]
	public string EditProfileLink
	{
		get
		{
			try
			{
				return Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetEditProfileUrl(SPServiceContext.Current);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2480194u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.EditProfileLink:Exception:{0}", ex.ToString());
				throw;
			}
		}
	}

	private Microsoft.Office.Server.UserProfiles.PeopleData MyPeopleData
	{
		get
		{
			if (m_peopleData == null)
			{
				m_peopleData = Microsoft.Office.Server.UserProfiles.PeopleData.GetPeopleData(m_viewerProfile);
			}
			return m_peopleData;
		}
	}

	private bool IsProfilePropertyWriteEnabled
	{
		get
		{
			if (!m_ProfileProperyWritesEnabled.HasValue)
			{
				bool flag = false;
				try
				{
					flag = VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.ProfilePropertiesCSOM);
					ULS.SendTraceTag(5883486u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0} flight is enabled : {1}", ExpFeatureId.ProfilePropertiesCSOM, flag);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(5883487u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Check for {0} flight failed. Exception: {1}", ExpFeatureId.ProfilePropertiesCSOM, ex);
				}
				m_ProfileProperyWritesEnabled = flag;
			}
			return m_ProfileProperyWritesEnabled.Value;
		}
	}

	[ClientCallable]
	public PeopleManager()
	{
		using (new SPMonitoredScope("PeopleManager.LoadFullProfile", TraceSeverity.Medium))
		{
			ProfileLoader profileLoader = ProfileLoader.GetProfileLoader();
			profileLoader.LoadFullProfile = true;
			m_viewerProfile = profileLoader.GetUserProfile();
		}
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public string[] GetFollowedTags(int cTagsToFetch)
	{
		UserProfileValueCollection userProfileValueCollection = null;
		List<string> list = new List<string>();
		if (m_viewerProfile != null)
		{
			try
			{
				userProfileValueCollection = m_viewerProfile["SPS-HashTags"];
			}
			catch (ArgumentException ex)
			{
				ULS.SendTraceTag(2376919u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "GetFollowedTags - exception from column fetch: " + ex.ToString());
			}
			if (userProfileValueCollection != null)
			{
				foreach (string item in userProfileValueCollection)
				{
					if (cTagsToFetch != 0)
					{
						cTagsToFetch = checked(cTagsToFetch - 1);
						int num = list.BinarySearch(item, StringComparer.Ordinal);
						if (num < 0)
						{
							list.Insert(~num, item);
						}
						continue;
					}
					break;
				}
			}
		}
		string[] array = new string[list.Count];
		list.CopyTo(array);
		return array;
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public static HashTagCollection GetTrendingTags()
	{
		string key = ((SPContext.Current.Site.SiteSubscription != null) ? ("TrendingTagsKey" + SPContext.Current.Site.SiteSubscription.Id) : ("TrendingTagsKey" + SPServiceApplicationUtilities.DefaultPartitionId));
		Collection<HashTag> collection = null;
		object obj = null;
		Microsoft.Office.Server.UserProfiles.TTagsDistributedCache tTagsDistributedCache = Microsoft.Office.Server.UserProfiles.TTagsDistributedCache.GetTTagsDistributedCache();
		if (tTagsDistributedCache != null)
		{
			obj = tTagsDistributedCache.Get(key);
		}
		if (obj == null)
		{
			collection = new Collection<HashTag>();
			try
			{
				using KeywordQuery keywordQuery = new KeywordQuery();
				ResultTableCollection resultTableCollection = null;
				string text = DateTime.UtcNow.AddDays(-6.0).ToString("u");
				keywordQuery.QueryText = "MicroBlogType:2 OR MicroBlogType:4 write>=\"" + text + "\"";
				keywordQuery.Refiners = "Tags(filter=20/0/*,sort=frequency/descending)";
				keywordQuery.ClientType = QueryLogClientType.TrendingTagsQuery.ToString();
				SearchExecutor searchExecutor = new SearchExecutor();
				resultTableCollection = searchExecutor.ExecuteQuery_Client(keywordQuery);
				IEnumerable<ResultTable> enumerable = resultTableCollection.Filter("TableType", "RefinementResults");
				DataRowCollection dataRowCollection = null;
				using (IEnumerator<ResultTable> enumerator = enumerable.GetEnumerator())
				{
					if (enumerator.MoveNext())
					{
						ResultTable current = enumerator.Current;
						dataRowCollection = current.ResultRows;
					}
				}
				foreach (DataRow item in dataRowCollection)
				{
					string tag = (string)item["RefinementValue"];
					uint count = Convert.ToUInt32((long)item["RefinementCount"]);
					collection.Add(new HashTag(tag, count));
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2388448u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "PeopleManager.GetTrendingTags - exception in query code: " + ex.ToString());
			}
			tTagsDistributedCache?.PutAsynchronous(key, collection);
		}
		else
		{
			collection = (Collection<HashTag>)obj;
		}
		return new HashTagCollection(collection);
	}

	public void LoadMyData(PeopleDataTypes dataTypes)
	{
		try
		{
			LoadData(m_viewerProfile.AccountName, dataTypes, "PeopleManager.LoadMyData");
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2480155u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.LoadMyData:Exception:{0}", ex.ToString());
			throw;
		}
	}

	public void LoadData(string accountName, PeopleDataTypes dataTypes)
	{
		try
		{
			LoadData(accountName, dataTypes, "PeopleManager.LoadData");
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2480156u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.LoadData:Exception:{0}", ex.ToString());
			throw;
		}
	}

	private void LoadData(string accountName, PeopleDataTypes dataTypes, string callerInfo)
	{
		using (new SPMonitoredScope(callerInfo))
		{
			MyPeopleData.LoadData(dataTypes, accountName);
		}
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public PersonProperties GetMyProperties()
	{
		try
		{
			return (m_viewerProfile == null) ? null : new PersonProperties(m_viewerProfile, following: false);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2480157u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.GetMyProperties:Exception:{0}", ex.ToString());
			throw;
		}
	}

	internal static UserProfile GetUserProfile(string accountName)
	{
		return GetUserProfile(accountName, createIfNotExist: false);
	}

	internal static UserProfile GetUserProfile(string accountName, bool createIfNotExist)
	{
		if (accountName == null)
		{
			throw new ArgumentNullException("accountName");
		}
		UserProfileManager userProfileManager = new UserProfileManager();
		UserProfile userProfile = null;
		try
		{
			return userProfileManager.GetUserProfile(accountName, doNotResolveToMasterAccount: false, loadFullProfile: true);
		}
		catch (UserNotFoundException ex)
		{
			if (!createIfNotExist)
			{
				throw;
			}
			ULS.SendTraceTag(6095260u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "PeopleManager.GetUserProfile: No UserProfile found for AccountName: [{0}]. Will try creating profile. Exception:{1}", accountName, ex.ToString());
			try
			{
				return userProfileManager.CreateUserProfile(accountName);
			}
			catch (UserExistsException)
			{
				return userProfileManager.GetUserProfile(accountName, doNotResolveToMasterAccount: false, loadFullProfile: true);
			}
		}
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public PersonProperties GetPropertiesFor(string accountName)
	{
		try
		{
			return GetPropertiesFor(GetUserProfile(accountName));
		}
		catch (UserNotFoundException ex)
		{
			ULS.SendTraceTag(2480158u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "PeopleManager.GetPropertiesFor:UserNotFoundException:{0}", ex.ToString());
			return null;
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(2480159u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.GetPropertiesFor:Exception:{0}", ex2.ToString());
			throw;
		}
	}

	internal PersonProperties GetPropertiesFor(UserProfile profile)
	{
		return new PersonProperties(profile, MyPeopleData.AmIFollowing(profile));
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public string GetUserProfilePropertyFor(string accountName, string propertyName)
	{
		try
		{
			PersonProperties propertiesFor = GetPropertiesFor(accountName);
			if (propertiesFor == null)
			{
				return string.Empty;
			}
			IDictionary<string, string> userProfileProperties = propertiesFor.UserProfileProperties;
			if (userProfileProperties.ContainsKey(propertyName))
			{
				return userProfileProperties[propertyName];
			}
			return string.Empty;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2480160u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.GetUserProfilePropertyFor:Exception:{0}", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public IEnumerable<string> GetUserProfilePropertiesFor(UserProfilePropertiesForUser propertiesForUser)
	{
		try
		{
			if (propertiesForUser == null || propertiesForUser.GetPropertyNames() == null)
			{
				return new List<string>();
			}
			PersonProperties propertiesFor = GetPropertiesFor(propertiesForUser.AccountName);
			if (propertiesFor == null)
			{
				return new List<string>();
			}
			string[] propertyNames = propertiesForUser.GetPropertyNames();
			List<string> list = new List<string>(propertyNames.Length);
			IDictionary<string, string> userProfileProperties = propertiesFor.UserProfileProperties;
			string[] array = propertyNames;
			foreach (string key in array)
			{
				if (userProfileProperties.ContainsKey(key))
				{
					list.Add(userProfileProperties[key]);
				}
				else
				{
					list.Add(string.Empty);
				}
			}
			return list;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2480161u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.GetUserProfilePropertiesFor:Exception:{0}", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public List<PersonProperties> GetMySuggestions()
	{
		try
		{
			using (new SPMonitoredScope("PeopleManager.GetMySuggestions"))
			{
				DateTime myFollowSuggestionLastUpdateTime = MyPeopleData.MyFollowSuggestionLastUpdateTime;
				if (DateTime.UtcNow.Subtract(myFollowSuggestionLastUpdateTime).TotalHours > 24.0)
				{
					ULS.SendTraceTag(2959135u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "PeopleManager.GetMySuggestions: Updating SuggestedPeople for user:" + m_viewerProfile.AccountName);
					SuggestionType suggestionType = SuggestionType.AnalyticsColleague;
					List<string> rejectedSuggestions = GetRejectedSuggestions(m_viewerProfile, suggestionType);
					List<string> suggestedAccountNames = SuggestedPeopleSearch(m_viewerProfile, SPContext.Current.Site, rejectedSuggestions);
					UpdateSuggestions(m_viewerProfile, suggestedAccountNames, suggestionType);
					MyPeopleData.LoadMyData(PeopleDataTypes.FollowSuggestions);
				}
				return MyPeopleData.MyFollowSuggestionList;
			}
		}
		catch (SuggestedPeopleSearchException ex)
		{
			ULS.SendTraceTag(2959136u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.GetMySuggestions:{0}", (ex.InnerException != null) ? ex.InnerException : ex);
			return MyPeopleData.MyFollowSuggestionList;
		}
		catch (SuggestedPeopleUpdateException ex2)
		{
			ULS.SendTraceTag(2959137u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.GetMySuggestions:{0}", (ex2.InnerException != null) ? ex2.InnerException : ex2);
			return MyPeopleData.MyFollowSuggestionList;
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(2480162u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.GetMySuggestions:Exception:{0}", ex3.ToString());
			throw;
		}
	}

	private static List<string> GetRejectedSuggestions(UserProfile user, SuggestionType suggestionType)
	{
		Suggestion[] suggestions = user.Suggestions.GetSuggestions(suggestionType, SuggestionStatus.Rejected);
		List<string> list = new List<string>();
		for (int i = 0; i < suggestions.Length; i = checked(i + 1))
		{
			list.Add(suggestions[i].Value);
		}
		return list;
	}

	private static List<string> SuggestedPeopleSearch(UserProfile user, SPSite site, List<string> rejectedAccountNames)
	{
		List<string> list = new List<string>();
		try
		{
			using KeywordQuery keywordQuery = new KeywordQuery(site);
			keywordQuery.SourceId = new Guid("b09a7990-05ea-4af9-81ef-edfab16c4e31");
			keywordQuery.QueryText = "secondlevelcolleagues:" + user.m_Guid;
			keywordQuery.TrimDuplicates = false;
			keywordQuery.RankingModelId = "68C8C3E6-B1C8-4D7C-AB16-CED900EECD59";
			keywordQuery.IsCachable = true;
			keywordQuery.RowLimit = 100;
			SearchExecutor searchExecutor = new SearchExecutor();
			ResultTableCollection resultTableCollection = searchExecutor.ExecuteQuery(keywordQuery);
			if (resultTableCollection == null)
			{
				throw new SuggestedPeopleSearchException("Search for suggested people failed: ResultTableCollection is null.");
			}
			IEnumerable<ResultTable> enumerable = resultTableCollection.Filter("TableType", KnownTableTypes.RelevantResults);
			if (enumerable == null)
			{
				throw new SuggestedPeopleSearchException("Search for suggested people failed: ResultTableEnum is null.");
			}
			ResultTable resultTable = enumerable.FirstOrDefault();
			if (resultTable == null || resultTable.ResultRows == null)
			{
				throw new SuggestedPeopleSearchException("Search for suggested people failed: ResultTable is null.");
			}
			int num = 0;
			string empty = string.Empty;
			foreach (DataRow resultRow in resultTable.ResultRows)
			{
				if (num >= 20)
				{
					break;
				}
				if (resultRow["AccountName"] != null)
				{
					empty = resultRow["AccountName"].ToString().ToUpperInvariant();
					if (!rejectedAccountNames.Contains(empty))
					{
						list.Add(empty);
						num = checked(num + 1);
					}
				}
			}
		}
		catch (Exception inner)
		{
			throw new SuggestedPeopleSearchException("Search for suggested people failed.", inner);
		}
		return list;
	}

	private static void UpdateSuggestions(UserProfile user, List<string> suggestedAccountNames, SuggestionType suggestionType)
	{
		checked
		{
			try
			{
				user.Suggestions.DeleteAllSuggested(suggestionType);
				user.Suggestions.Add(suggestionType, "placeholder", 1.0);
				if (suggestedAccountNames.Count > 0)
				{
					int num = 0;
					{
						foreach (string suggestedAccountName in suggestedAccountNames)
						{
							double weight = suggestedAccountNames.Count - num;
							user.Suggestions.Add(suggestionType, suggestedAccountName, weight);
							num++;
						}
						return;
					}
				}
				ULS.SendTraceTag(2959138u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "PeopleManager.GetMySuggestions: No suggestions from search to update for user: {0}. Only inserting placeholder.", user.AccountName);
			}
			catch (Exception inner)
			{
				throw new SuggestedPeopleUpdateException("Updating suggested people failed.", inner);
			}
		}
	}

	[ClientCallable]
	public void HideSuggestion(string accountName)
	{
		try
		{
			UserProfile userProfile = GetUserProfile(accountName);
			m_viewerProfile.Suggestions.Add(SuggestionType.AnalyticsColleague, userProfile.AccountName, 0.0, SuggestionStatus.Rejected);
			MyPeopleData.Clear();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2480163u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.HideSuggestion:Exception:{0}", ex.ToString());
			throw;
		}
	}

	[ClientCallable]
	public void Follow(string accountName)
	{
		try
		{
			if (SPContext.Current != null && SPContext.Current.Site != null && SPContext.Current.Site.WebApplication != null && !SPContext.Current.Site.WebApplication.IsUserLicensedForEntity("MySites"))
			{
				SPUserEngagement.WriteLog("S0UserPeopleFollowAttempt");
				throw new SPException(string.Format(CultureInfo.CurrentUICulture, SPUtility.GetLocalizedString("$Resources:RequiredUserLicenseMissing", "core", checked((uint)CultureInfo.CurrentUICulture.LCID)), new object[1] { SPResource.GetString(CultureInfo.CurrentUICulture, "Newsfeed_Title") }));
			}
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForWrite(m_viewerProfile);
			UserProfile userProfile = GetUserProfile(accountName);
			m_viewerProfile.Colleagues.Create(userProfile, ColleagueGroupType.General, StringResourceManager.GetString("QuickLinks_DefaultGroup_Text"), isInWorkgroup: false, Colleague.GetPolicy(m_viewerProfile).DefaultPrivacy);
			MyPeopleData.Clear();
		}
		catch (PrivacyItemDataException ex)
		{
			ULS.SendTraceTag(2480195u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.Follow:Exception:{0}", ex.ToString());
			throw new PrivacyItemDataException(StringResourceManager.GetString("Exception_People_Following"), ex);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(2480196u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.Follow:Exception:{0}", ex2.ToString());
			throw;
		}
		LogFollowingEngagementData("Follow", "Person", accountName, "null");
	}

	[ClientCallable]
	public void StopFollowing(string accountName)
	{
		try
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForWrite(m_viewerProfile);
			UserProfile userProfile = GetUserProfile(accountName);
			Colleague colleague = ((!m_viewerProfile.PrivacyItemLoader.ColleaguesLoaded()) ? m_viewerProfile.PrivacyItemLoader.GetColleagueObject(userProfile.RecordId) : m_viewerProfile.Colleagues[userProfile]);
			colleague.Delete();
			MyPeopleData.Clear();
		}
		catch (PrivacyItemDataException ex)
		{
			ULS.SendTraceTag(2480197u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.StopFollowing:Exception:{0}", ex.ToString());
			throw new PrivacyItemDataException(StringResourceManager.GetString("Exception_People_StopFollowing"), ex);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(2480198u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.StopFollowing:Exception:{0}", ex2.ToString());
			throw;
		}
		LogFollowingEngagementData("StopFollowing", "Person", accountName, "null");
	}

	[ClientCallable]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	public void FollowTag(Guid value)
	{
		try
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForWrite(m_viewerProfile);
			TaxonomySession taxonomySession = new TaxonomySession(SPServiceContext.Current);
			Term term = taxonomySession.GetTerm(value);
			m_viewerProfile["SPS-HashTags"].AddTaxonomyTerm(term);
			m_viewerProfile.Commit();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2480199u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.FollowTag:Exception:{0}", ex.ToString());
			throw;
		}
		LogFollowingEngagementData("Follow", "HashTag", value.ToString(), "null");
	}

	[ClientCallable]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	public void StopFollowingTag(Guid value)
	{
		try
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForWrite(m_viewerProfile);
			TaxonomySession taxonomySession = new TaxonomySession(SPServiceContext.Current);
			Term term = taxonomySession.GetTerm(value);
			m_viewerProfile["SPS-HashTags"].RemoveTaxonomyTerm(term);
			m_viewerProfile.Commit();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2480200u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.StopFollowingTag:Exception:{0}", ex.ToString());
			throw;
		}
		LogFollowingEngagementData("StopFollowing", "HashTag", value.ToString(), "null");
	}

	internal static void LogFollowingEngagementData(string followingType, string targetObjectType, string targetObjectId, string resultType)
	{
		try
		{
			SPUserEngagement.WriteLog(followingType + targetObjectType, new Dictionary<string, object>
			{
				{ "targetObjectId", targetObjectId },
				{ "resultType", resultType },
				{
					"YammerSwitch",
					YammerSwitch.IsEnabledNullable.HasValue ? YammerSwitch.IsEnabled.ToString() : "null"
				}
			});
			SPSocialFollowing sPSocialFollowing = new SPSocialFollowing(followingType, targetObjectType, targetObjectId, resultType, YammerSwitch.IsEnabledNullable.HasValue ? YammerSwitch.IsEnabled.ToString() : "null");
			sPSocialFollowing.WriteLog();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4064024u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Engagement logging failure: {0}", ex.ToString());
		}
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public bool AmIFollowing(string accountName)
	{
		try
		{
			using (new SPMonitoredScope("PeopleManager.AmIFollowing"))
			{
				return MyPeopleData.AmIFollowing(accountName);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2480201u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.AmIFollowing:Exception:{0}", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public static bool IsFollowing(string possibleFollowerAccountName, string possibleFolloweeAccountName)
	{
		try
		{
			using (new SPMonitoredScope("PeopleManager.IsFollowing"))
			{
				UserProfile userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
				Microsoft.Office.Server.UserProfiles.PeopleData peopleData = Microsoft.Office.Server.UserProfiles.PeopleData.GetPeopleData(userProfile, PeopleDataTypes.IsFollowing, possibleFollowerAccountName, null, possibleFolloweeAccountName);
				return peopleData.IsFollowing(possibleFollowerAccountName, possibleFolloweeAccountName);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2480202u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.IsFollowing:Exception:{0}", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public List<PersonProperties> GetPeopleFollowedByMe()
	{
		try
		{
			using (new SPMonitoredScope("PeopleManager.GetPeopleFollowedByMe"))
			{
				return MyPeopleData.MyFollowingList;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2480203u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.GetPeopleFollowedByMe:Exception:{0}", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public List<PersonProperties> GetPeopleFollowedBy(string accountName)
	{
		try
		{
			using (new SPMonitoredScope("PeopleManager.GetPeopleFollowedBy"))
			{
				return MyPeopleData.GetFollowingList(accountName);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2480204u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.GetPeopleFollowedBy:Exception:{0}", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public List<PersonProperties> GetMyFollowers()
	{
		try
		{
			using (new SPMonitoredScope("PeopleManager.GetMyFollowers"))
			{
				return MyPeopleData.MyFollowerList;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2480205u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.GetMyFollowers:Exception:{0}", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public List<PersonProperties> GetFollowersFor(string accountName)
	{
		try
		{
			using (new SPMonitoredScope("PeopleManager.GetFollowersFor"))
			{
				return MyPeopleData.GetFollowerList(accountName);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2480206u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.GetFollowersFor:Exception:{0}", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public bool AmIFollowedBy(string accountName)
	{
		try
		{
			using (new SPMonitoredScope("PeopleManager.AmIFollowedBy"))
			{
				return MyPeopleData.AmIFollowedBy(accountName);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2480207u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.AmIFollowedBy:Exception:{0}", ex.ToString());
			throw;
		}
	}

	[ClientCallable]
	public void SetSingleValueProfileProperty(string accountName, string propertyName, string propertyValue)
	{
		if (string.IsNullOrEmpty(accountName))
		{
			throw new ArgumentNullException("accountName");
		}
		if (string.IsNullOrEmpty(propertyName))
		{
			throw new ArgumentNullException("propertyName");
		}
		if (!IsProfilePropertyWriteEnabled)
		{
			ULS.SendTraceTag(5883468u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "PeopleManager.SetSingleValueProfileProperty(accountName={0},propertyName={1}) - Profile Write CSOM Flight is not enabled.", accountName, propertyName);
			return;
		}
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("CSOM_SetSingleValueProperty", TaggingUtilities.ReserveTag(5883469u), TaggingUtilities.ReserveTag(5883470u), TaggingUtilities.ReserveTag(5883471u));
		try
		{
			List<string> list = new List<string>(1);
			list.Add(propertyValue);
			UpdateUserProfileProperty(accountName, propertyName, list);
			sPReliabilityMonitor.Success();
		}
		catch (Exception ex)
		{
			if (ex is UnauthorizedAccessException)
			{
				ULS.SendTraceTag(5883472u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "PeopleManager.SetSingleValueProfileProperty(accountName={0},propertyName={1}) - Exception: {2}", accountName, propertyName, ex);
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5883473u), ex);
			}
			else if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsProfilePropertyException(ex))
			{
				ULS.SendTraceTag(5883474u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "PeopleManager.SetSingleValueProfileProperty(accountName={0},propertyName={1}) - Exception: {2}", accountName, propertyName, ex);
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5883475u), ex);
			}
			else
			{
				ULS.SendTraceTag(5883476u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.SetSingleValueProfileProperty(accountName={0},propertyName={1}) - Exception: {2}", accountName, propertyName, ex);
			}
			sPReliabilityMonitor.UnexpectedFailure(ex);
			throw;
		}
	}

	[ClientCallable]
	public void SetMultiValuedProfileProperty(string accountName, string propertyName, IList<string> propertyValues)
	{
		if (string.IsNullOrEmpty(accountName))
		{
			throw new ArgumentNullException("accountName");
		}
		if (string.IsNullOrEmpty(propertyName))
		{
			throw new ArgumentNullException("propertyName");
		}
		if (!IsProfilePropertyWriteEnabled)
		{
			ULS.SendTraceTag(5883477u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "PeopleManager.SetMultiValuedProfileProperty(accountName={0},propertyName={1}) - Profile Write CSOM Flight is not enabled.", accountName, propertyName);
			return;
		}
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("CSOM_SetMultiValueProperty", TaggingUtilities.ReserveTag(5883478u), TaggingUtilities.ReserveTag(5883479u), TaggingUtilities.ReserveTag(5883480u));
		try
		{
			UpdateUserProfileProperty(accountName, propertyName, propertyValues);
			sPReliabilityMonitor.Success();
		}
		catch (Exception ex)
		{
			if (ex is UnauthorizedAccessException)
			{
				ULS.SendTraceTag(5883481u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "PeopleManager.SetMultiValuedProfileProperty(accountName={0},propertyName={1}) - Exception: {2}", accountName, propertyName, ex);
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5883482u), ex);
			}
			else if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsProfilePropertyException(ex))
			{
				ULS.SendTraceTag(5883483u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "PeopleManager.SetMultiValuedProfileProperty(accountName={0},propertyName={1}) - Exception: {2}", accountName, propertyName, ex);
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5883484u), ex);
			}
			else
			{
				ULS.SendTraceTag(5883485u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.SetMultiValuedProfileProperty(accountName={0},propertyName={1}) - Exception: {2}", accountName, propertyName, ex);
			}
			sPReliabilityMonitor.UnexpectedFailure(ex);
			throw;
		}
	}

	private static void UpdateUserProfileProperty(string accountName, string propertyName, IList<string> propertyValues)
	{
		if (string.IsNullOrEmpty(accountName))
		{
			throw new ArgumentNullException("accountName");
		}
		if (string.IsNullOrEmpty("propertyName"))
		{
			throw new ArgumentNullException("propertyName");
		}
		UserProfile userProfile = GetUserProfile(accountName);
		Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForWrite(userProfile);
		UserProfileValueCollection userProfileValueCollection = userProfile[propertyName];
		if (propertyValues == null || propertyValues.Count == 0)
		{
			userProfileValueCollection.Value = null;
		}
		else if (propertyValues.Count == 1)
		{
			userProfileValueCollection.Value = propertyValues[0];
		}
		else
		{
			userProfileValueCollection.Value = propertyValues;
		}
		if (!string.Equals("SPS-RegionalSettings-Initialized", propertyName, StringComparison.OrdinalIgnoreCase) && Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsRegionalOrLanguageProperty(propertyName))
		{
			userProfile["SPS-RegionalSettings-Initialized"].Value = true;
		}
		userProfile.Commit();
	}

	[ClientCallable]
	public void SetMyProfilePicture(Stream picture)
	{
		try
		{
			if (!IsPersonCurrentUser(m_viewerProfile))
			{
				throw new UnauthorizedAccessException();
			}
			if (picture == null || picture.Length > 5000000)
			{
				throw new ArgumentException("Invalid argument: picture");
			}
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				SetUsersPicture(picture, m_viewerProfile, null, allowUnsafeUpdates: false);
			});
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2480208u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.SetMyProfilePicture:Exception:{0}", ex.ToString());
			throw;
		}
	}

	[ClientCallable]
	public string GetDefaultDocumentLibrary(string accountName, bool createSiteIfNotExists, PersonalSiteCreationPriority siteCreationPriority)
	{
		UserProfile userProfile = m_viewerProfile;
		string accountName2 = userProfile.AccountName;
		string text = "";
		ULS.SendTraceTag(5883535u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "PeopleManager.GetDefaultDocumentLibrary: accountName: [{0}], logged in user: [{1}], createSiteIfNotExists: [{2}], siteCreationPriority: [{3}]", accountName, accountName2, createSiteIfNotExists, siteCreationPriority);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("accountName", accountName);
		dictionary.Add("loggedInUser", accountName2);
		dictionary.Add("createSiteIfNotExists", createSiteIfNotExists);
		dictionary.Add("siteCreationPriority", siteCreationPriority);
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MySiteDiscoveryAPI - GetDefaultDocumentLibrary", TaggingUtilities.ReserveTag(6428449u), TaggingUtilities.ReserveTag(6428450u), TaggingUtilities.ReserveTag(6428451u), SPLogType.Diagnostic);
		try
		{
			if (!string.IsNullOrEmpty(accountName) && !accountName.Equals(accountName2, StringComparison.OrdinalIgnoreCase))
			{
				try
				{
					using SPSite sPSite = new SPSite(userProfile.UserProfileManager.MySiteHostUrl);
					string encodedUserClaim = Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.GetEncodedUserClaim(accountName, sPSite.RootWeb);
					userProfile = GetUserProfile(encodedUserClaim, createIfNotExist: true);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(5883536u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.GetDefaultDocumentLibrary: Exception getting UserProfile for AccountName: [{0}]. Exception: {1}", accountName, ex.ToString());
					throw;
				}
			}
			if (userProfile != null)
			{
				if (userProfile.PersonalSite == null && createSiteIfNotExists)
				{
					Guid workItemType = Guid.Empty;
					userProfile.CreatePersonalSiteEnque(isInteractive: true, out workItemType);
					if (siteCreationPriority == PersonalSiteCreationPriority.High)
					{
						Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState siteSyncProvisioningState = (Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState)userProfile.CreatePersonalSiteFromWorkItem(workItemType);
						ULS.SendTraceTag(5883537u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "PeopleManager.GetDefaultDocumentLibrary: CreatePersonalSiteFromWorkItem for AccountName: [{0}] for site: [{1}] returned result: {2}", accountName, userProfile.UserProfileManager.MySiteHostUrl, siteSyncProvisioningState.ToString());
						switch (siteSyncProvisioningState)
						{
						case Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.Created:
							userProfile = GetUserProfile(userProfile.AccountName);
							break;
						case Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.NonRetryableException:
							throw new PersonalSiteCreateException(StringResourceManager.GetString("Exception_UserProfile_cs25"));
						}
					}
				}
				if (userProfile.PersonalSite != null)
				{
					text = ((userProfile.PersonalSite.CompatibilityLevel < 15) ? userProfile.PersonalSite.Url : UserProfile.GetMySiteDocumentLibraryFullUrl(userProfile, defaultView: false));
				}
			}
			sPReliabilityMonitor.Success(dictionary);
		}
		catch (Exception ex2)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex2, dictionary);
			ULS.SendTraceTag(5883538u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.GetDefaultDocumentLibrary:AccountName: [{0}], logged in user: [{1}],  Site: [{2}], createSiteIfNotExists: [{3}], siteCreationPriority: [{4}], Exception: {5}", accountName, accountName2, (userProfile != null) ? userProfile.PersonalUrl.ToString() : "", createSiteIfNotExists, siteCreationPriority, ex2.ToString());
			ClientServiceException ex3 = new ClientServiceException();
			ex3.ErrorInformation = new ErrorInformation();
			if (ex2.GetType() == typeof(UnauthorizedAccessException))
			{
				ex3.ErrorInformation.HttpStatusCode = HttpStatusCode.Unauthorized;
			}
			else if (ex2.GetType() == typeof(FileNotFoundException))
			{
				ex3.ErrorInformation.HttpStatusCode = HttpStatusCode.NotFound;
			}
			else
			{
				ex3.ErrorInformation.HttpStatusCode = HttpStatusCode.InternalServerError;
			}
			throw ex3;
		}
		ULS.SendTraceTag(5883539u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "PeopleManager.GetDefaultDocumentLibrary: Returning Personal Site Documents Path [{0}], passed in accountName: [{1}], logged in user: [{2}], createSiteIfNotExists: [{3}], siteCreationPriority: [{4}]", text, accountName, accountName2, createSiteIfNotExists, siteCreationPriority);
		return text;
	}

	internal static string SetUsersPicture(Stream picture, string userName, Hashtable properties, bool allowUnsafeUpdates)
	{
		return SetUsersPicture(picture, null, userName, properties, allowUnsafeUpdates);
	}

	internal static string SetUsersPicture(Stream picture, Stream largePicture, string userName, Hashtable properties, bool allowUnsafeUpdates)
	{
		string text = null;
		try
		{
			UserProfileManager userProfileManager = new UserProfileManager();
			UserProfile userProfile = userProfileManager.GetUserProfile(userName);
			return SetUsersPicture(picture, largePicture, userProfile, properties, allowUnsafeUpdates);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2480209u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.SetUsersPicture:Exception:{0}", ex.ToString());
			throw;
		}
	}

	private static string SetUsersPicture(Stream picture, UserProfile up, Hashtable properties, bool allowUnsafeUpdates)
	{
		return SetUsersPicture(picture, null, up, properties, allowUnsafeUpdates);
	}

	private static string SetUsersPicture(Stream picture, Stream largePicture, UserProfile up, Hashtable properties, bool allowUnsafeUpdates)
	{
		string text = null;
		using Microsoft.Office.Server.UserProfiles.SafeSPFolderHandle safeSPFolderHandle = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetOrCreatePictureFolder(new UserProfileManager().MySiteHostUrl, ProfileType.User, createIfNotFound: true);
		string text2 = up.GenerateFileName(bCollision: false);
		if (allowUnsafeUpdates)
		{
			safeSPFolderHandle.Folder.ParentWeb.AllowUnsafeUpdates = true;
		}
		if (properties == null)
		{
			properties = new Hashtable();
		}
		if (!properties.ContainsKey("DefaultPictureLastTimeModified"))
		{
			properties.Add("DefaultPictureLastTimeModified", null);
		}
		SPFile sPFile = null;
		Exception ex = null;
		using (Bitmap bitmap = new Bitmap(picture, useIcm: true))
		{
			if (!IsImageFormatSupported(bitmap))
			{
				throw new ArgumentException("");
			}
			try
			{
				if (largePicture != null)
				{
					using Bitmap bitmap2 = new Bitmap(largePicture, useIcm: true);
					if (!IsImageFormatSupported(bitmap2))
					{
						throw new ArgumentException("");
					}
					Microsoft.Office.Server.UserProfiles.UserProfilePhotos.CreateThumbnail(bitmap2, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.LargeThumbnailSize, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.LargeThumbnailSize, safeSPFolderHandle.Folder, text2 + "_LThumb.jpg", properties);
				}
				else
				{
					Microsoft.Office.Server.UserProfiles.UserProfilePhotos.CreateThumbnail(bitmap, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.LargeThumbnailSize, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.LargeThumbnailSize, safeSPFolderHandle.Folder, text2 + "_LThumb.jpg", properties);
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(2480210u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.SetUsersPicture:Update large picture:Exception:{0}", ex2.ToString());
				ex = ex2;
			}
			try
			{
				sPFile = Microsoft.Office.Server.UserProfiles.UserProfilePhotos.CreateThumbnail(bitmap, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.MediumThumbnailSize, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.MediumThumbnailSize, safeSPFolderHandle.Folder, text2 + "_MThumb.jpg", properties);
				text = sPFile.Url;
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(2480211u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.SetUsersPicture:Update medium picture:Exception:{0}", ex.ToString());
				ex = ex3;
			}
			try
			{
				Microsoft.Office.Server.UserProfiles.UserProfilePhotos.CreateThumbnail(bitmap, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.SmallThumbnailSize, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.SmallThumbnailSize, safeSPFolderHandle.Folder, text2 + "_SThumb.jpg", properties);
			}
			catch (Exception ex4)
			{
				ULS.SendTraceTag(2480212u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PeopleManager.SetUsersPicture:Update small picture:Exception:{0}", ex.ToString());
				ex = ex4;
			}
		}
		if (text != null)
		{
			if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.UseEnhancedBrowserCachingForUserPhotos)
			{
				bool isPlaceholderPicture = sPFile.Properties.ContainsKey("DefaultPictureLastTimeModified") && sPFile.Properties["DefaultPictureLastTimeModified"] != null;
				bool isExchangeSyncedPicture = sPFile.Properties.ContainsKey("ExternalEcpPhotoUrl") && !string.IsNullOrEmpty(sPFile.Properties["ExternalEcpPhotoUrl"] as string);
				text = safeSPFolderHandle.Folder.ParentWeb.Site.MakeFullUrl(text);
				up.UpdatePictureUrlAndTimestamp(text, isPlaceholderPicture, isExchangeSyncedPicture, allowUnsafeUpdates);
			}
			else
			{
				up["PictureURL"].Value = safeSPFolderHandle.Folder.ParentWeb.Site.MakeFullUrl(text);
				up.Commit(allowUnsafeUpdates);
			}
		}
		if (ex != null)
		{
			throw ex;
		}
		return text;
	}

	internal static bool IsPersonCurrentUser(UserProfile person)
	{
		UserProfile userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
		if (userProfile == null)
		{
			return false;
		}
		return userProfile.ID == person.ID;
	}

	private static bool IsImageFormatSupported(Image image)
	{
		if (image.RawFormat.Equals(ImageFormat.Jpeg) || image.RawFormat.Equals(ImageFormat.Bmp) || image.RawFormat.Equals(ImageFormat.Png))
		{
			return true;
		}
		return false;
	}
}
