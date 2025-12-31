using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.Script.Serialization;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.Project;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ProjectDiscoveryHelper : IDisposable
{
	[Flags]
	private enum QueryType
	{
		None = 0,
		Keywords = 1,
		FollowedItems = 2,
		FillIn = 4,
		Site = 8
	}

	private const string ObjectModelClientType = "ObjectModel1";

	private static string CacheFolderName = "Social";

	private static string DescriptionResourceString = "$Resources:spscore,ProjectDiscovery_WebPart_{0}_Description;";

	private static string TitleResourceString = "$Resources:spscore,ProjectDiscovery_WebPart_{0}_{1}_Title;";

	private static string RecommendationCacheKey = "MySiteRecommendationsCache";

	private static string ProfileExpertiseTagsString = "SPS-Responsibility";

	private static string ProfileInterestTagsString = "SPS-Interests";

	private static string RecommendedForManagedProperty = "recommendedfor:";

	private static string CategoryUrlArgument = "Category";

	private static string[] _categoryStrings = new string[2] { "Document", "Site" };

	private static int MaximumQueryLength = 2048;

	private static int MaximumKeywordLength = 20;

	private UserProfileManager _userProfileManager;

	private UserProfile _userProfile;

	private bool _personalSiteNotAvailable;

	private SPSite _personalSite;

	private SPWeb _personalWeb;

	private Uri _personalSiteUri;

	private SPFolder _propertyStorageFolder;

	private static string[] _selectProperties = new string[19]
	{
		"Rank", "Title", "Author", "Size", "Path", "Description", "Write", "PictureURL", "PictureThumbnailURL", "HitHighlightedSummary",
		"HitHighlightedProperties", "ContentClass", "IsDocument", "MetaDataAuthor", "FileExtension", "ContentTypeId", "SiteLogo", "recommendedfor", "ViewsRecentUniqueUsers"
	};

	internal static string[] SortTemplates = new string[16]
	{
		"viewsRecent", null, null, null, "viewsRecent", "viewsRecent", "viewsRecent", "viewsRecent", "recommendedForRankingModel", null,
		"recommendedForRankingModel", null, "viewsRecent", null, null, null
	};

	internal static string[] QueryTemplates = new string[16]
	{
		"modifiedBy:\"{mb}\" AND ({tc})", "modifiedBy:\"{mb}\" AND ({tc}) XRANK(cb={cb}) ({kw})", "({rf} OR modifiedBy:\"{mb}\") AND ({tc}) XRANK(cb={cb}) ({r2})", "({rf} OR modifiedBy:\"{mb}\") AND ({tc}) XRANK(cb={cb}) ({kw})", "viewsRecent>{vr} AND ({tc})", "({kw}) AND viewsRecent>{vr} AND ({tc})", "viewsRecent>{vr} AND ({tc})", "({kw}) AND viewsRecent>{vr} AND ({tc})", "(followRecommendedFor:{fr}* OR followRecommendedFor:00000000-0000-0000-0000-000000000000*) AND ({tc})", "(followRecommendedFor:{fr}* OR followRecommendedFor:00000000-0000-0000-0000-000000000000*) AND ({tc}) XRANK(cb={cb}) ({kw})",
		"(followRecommendedFor:{fr}* OR followRecommendedFor:00000000-0000-0000-0000-000000000000*) AND ({tc})", "(followRecommendedFor:{fr}* OR followRecommendedFor:00000000-0000-0000-0000-000000000000*) AND ({tc}) XRANK(cb={cb}) ({kw})", "modifiedBy:\"{mb}\" AND ({tc})", "modifiedBy:\"{mb}\" AND ({tc}) XRANK(cb={cb}) ({kw})", "({rf} OR modifiedBy:\"{mb}\") AND ({tc}) XRANK(cb={cb}) modifiedBy:\"{mb}\"", "({rf} OR modifiedBy:\"{mb}\") AND ({tc}) XRANK(cb={cb}) ({kw})"
	};

	private bool disposed;

	internal static string[] CategoryFilterStrings = new string[2] { "isDocument:1 AND NOT fileExtension:aspx", "contentclass:STS_Web OR contentclass:STS_Site" };

	public static ReadOnlyCollection<string> CategoryStrings => new ReadOnlyCollection<string>(_categoryStrings);

	public static Uri EditInterestsUri
	{
		get
		{
			if (CurrentWeb == null)
			{
				return null;
			}
			string text = CurrentWeb.Url.ToString();
			return new Uri(text + "/" + SPUtility.ContextLayoutsFolder + "/EditProfile.aspx?Interests=1");
		}
	}

	public static Uri EditExpertiseTagsUri
	{
		get
		{
			if (CurrentWeb == null)
			{
				return null;
			}
			string text = CurrentWeb.Url.ToString();
			return new Uri(text + "/" + SPUtility.ContextLayoutsFolder + "/EditProfile.aspx?Keywords=1");
		}
	}

	private static SPWeb CurrentWeb
	{
		get
		{
			if (SPContext.Current == null)
			{
				ULS.SendTraceTag(786637u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Verbose, "null SPContext");
				return null;
			}
			return SPContext.Current.Web;
		}
	}

	private static SPSite CurrentSite
	{
		get
		{
			if (SPContext.Current == null)
			{
				ULS.SendTraceTag(1716565u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Verbose, "null SPContext");
				return null;
			}
			return SPContext.Current.Site;
		}
	}

	private SPSite PersonalSite
	{
		get
		{
			if (_personalSite != null)
			{
				return _personalSite;
			}
			if (_personalSiteNotAvailable)
			{
				return null;
			}
			if (_personalSiteUri != null)
			{
				if (SPContext.Current != null && SPContext.Current.Site != null && _personalSiteUri.ToString().Equals(SPContext.Current.Site.Url, StringComparison.OrdinalIgnoreCase))
				{
					return SPContext.Current.Site;
				}
				try
				{
					_personalSite = new SPSite(_personalSiteUri.ToString());
				}
				catch (FileNotFoundException ex)
				{
					if (!ex.Message.StartsWith("The Web application at", StringComparison.CurrentCulture) || !ex.Message.Contains("could not be found"))
					{
						ULS.SendTraceTag(1864543u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, string.Concat("PersonalSite - error fetching from URL ", _personalSiteUri, " ", ex.ToString()));
					}
				}
				if (_personalSite != null)
				{
					return _personalSite;
				}
			}
			if (CurrentUserProfile == null)
			{
				_personalSiteNotAvailable = true;
				return null;
			}
			_personalSite = CurrentUserProfile.PersonalSite;
			if (_personalSite == null)
			{
				_personalSiteNotAvailable = true;
			}
			return _personalSite;
		}
	}

	private SPWeb PersonalWeb
	{
		get
		{
			if (_personalWeb != null)
			{
				return _personalWeb;
			}
			SPSite personalSite = PersonalSite;
			if (personalSite == null)
			{
				return null;
			}
			_personalWeb = personalSite.RootWeb;
			return _personalWeb;
		}
	}

	private SPFolder PropertyStorageFolder
	{
		get
		{
			if (_propertyStorageFolder != null)
			{
				return _propertyStorageFolder;
			}
			SPWeb personalWeb = PersonalWeb;
			if (personalWeb == null)
			{
				ULS.SendTraceTag(1716566u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, "PropertyStorageFolder: failed to fetch personal site");
				return null;
			}
			SPFolder folder = personalWeb.GetFolder(CacheFolderName);
			if (!folder.Exists)
			{
				ULS.SendTraceTag(1892624u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, "PropertyStorageFolder: failed to fetch users folder");
				return null;
			}
			_propertyStorageFolder = folder;
			return folder;
		}
	}

	private UserProfileManager UserProfileManager
	{
		get
		{
			if (_userProfileManager != null)
			{
				return _userProfileManager;
			}
			SPServiceContext sPServiceContext = null;
			if (HttpContext.Current == null)
			{
				if (CurrentSite == null)
				{
					return null;
				}
				sPServiceContext = SPServiceContext.GetContext(CurrentSite);
			}
			else
			{
				sPServiceContext = SPServiceContext.GetContext(HttpContext.Current);
			}
			try
			{
				_userProfileManager = new UserProfileManager(sPServiceContext);
			}
			catch (UserProfileApplicationNotAvailableException ex)
			{
				ULS.SendTraceTag(374942u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Verbose, "GetUserProfileManager - exception from UserProfileManager constructor: " + ex.ToString());
				return null;
			}
			return _userProfileManager;
		}
	}

	private UserProfile CurrentUserProfile
	{
		get
		{
			if (_userProfile != null)
			{
				return _userProfile;
			}
			string currentUserName = UserProfileGlobal.GetCurrentUserName();
			UserProfileManager userProfileManager = UserProfileManager;
			if (userProfileManager == null)
			{
				return null;
			}
			if (!userProfileManager.UserExists(currentUserName))
			{
				ULS.SendTraceTag(374943u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Verbose, "GetCurrentUserProfile - profile does not exist for user: " + currentUserName);
				return null;
			}
			_userProfile = userProfileManager.GetUserProfile(currentUserName);
			return _userProfile;
		}
	}

	public ProjectDiscoveryHelper()
	{
	}

	public ProjectDiscoveryHelper(Uri personalSiteUri)
	{
		if (personalSiteUri != null && string.IsNullOrWhiteSpace(personalSiteUri.ToString()))
		{
			personalSiteUri = null;
		}
		_personalSiteUri = personalSiteUri;
	}

	public void Dispose()
	{
		Dispose(disposing: true);
		GC.SuppressFinalize(this);
	}

	private void Dispose(bool disposing)
	{
		if (disposed)
		{
			return;
		}
		if (disposing)
		{
			if (_personalSite != null)
			{
				_personalSite.Dispose();
			}
			_personalSite = null;
		}
		disposed = true;
	}

	public static Uri GetAllRecommendationsUri(string categoryName)
	{
		if (CurrentWeb == null)
		{
			return null;
		}
		string text = CurrentWeb.Url.ToString();
		return new Uri(text + "/" + SPUtility.ContextLayoutsFolder + "/AllRecommendations.aspx?Category=" + categoryName);
	}

	internal void ClearCachedBlobForCurrentUser(ProjectDiscoveryCategory category)
	{
		CheckFormDigestAndThrowOnFailure();
		if (!ClearStoredPropertyForCurrentUser(RecommendationCacheKey + "_" + category))
		{
			throw new SPException("ClearCachedBlobForCurrentUser: unable to store cache blob");
		}
	}

	private bool ClearStoredPropertyForCurrentUser(string key)
	{
		SPFolder propertyStorageFolder = PropertyStorageFolder;
		if (propertyStorageFolder == null)
		{
			return false;
		}
		Hashtable properties = propertyStorageFolder.Properties;
		if (properties == null)
		{
			ULS.SendTraceTag(1892625u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, "ClearStoredPropertyForCurrentUser: failed to fetch users folder property bag, unable to store property");
			return false;
		}
		if (properties.ContainsKey(key))
		{
			properties.Remove(key);
		}
		bool flag = false;
		if (!CurrentWeb.Url.ToString().Equals(propertyStorageFolder.ParentWeb.Url.ToString()) && !propertyStorageFolder.ParentWeb.AllowUnsafeUpdates)
		{
			propertyStorageFolder.ParentWeb.AllowUnsafeUpdates = true;
			flag = true;
		}
		try
		{
			propertyStorageFolder.Update();
			propertyStorageFolder.ParentWeb.Update();
		}
		finally
		{
			if (flag)
			{
				propertyStorageFolder.ParentWeb.AllowUnsafeUpdates = false;
			}
		}
		return true;
	}

	internal void SaveCachedBlobForCurrentUser(CacheBlob cacheBlob, ProjectDiscoveryCategory category)
	{
		CheckFormDigestAndThrowOnFailure();
		if (cacheBlob == null)
		{
			ULS.SendTraceTag(1652117u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, "SaveCachedBlobForCurrentUser: null cache blob");
			throw new SPException("SaveCachedBlobForCurrentUser: null cache blob");
		}
		cacheBlob.DateCached = DateTime.UtcNow;
		string stringForCacheBlob = GetStringForCacheBlob(cacheBlob);
		if (string.IsNullOrEmpty(stringForCacheBlob))
		{
			ULS.SendTraceTag(1652118u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, "SaveCachedBlobForCurrentUser: unable to reserialize cache blob");
			throw new SPException("SaveCachedBlobForCurrentUser: unable to reserialize cache blob");
		}
		SaveStoredPropertyForCurrentUser(RecommendationCacheKey + "_" + category, stringForCacheBlob);
	}

	private void SaveStoredPropertyForCurrentUser(string key, string serializedSettings)
	{
		SPFolder propertyStorageFolder = PropertyStorageFolder;
		if (propertyStorageFolder == null)
		{
			throw new SPException("SaveStoredPropertyForCurrentUser: failed to fetch property storage folder");
		}
		Hashtable properties = propertyStorageFolder.Properties;
		if (properties == null)
		{
			ULS.SendTraceTag(2426509u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, "SaveStoredPropertyForCurrentUser: failed to fetch users folder property bag, unable to store property");
			throw new SPException("SaveStoredPropertyForCurrentUser: property bag on folder is null");
		}
		if (properties.ContainsKey(key))
		{
			properties[key] = serializedSettings;
		}
		else
		{
			properties.Add(key, serializedSettings);
		}
		bool flag = false;
		if (!CurrentWeb.Url.ToString().Equals(propertyStorageFolder.ParentWeb.Url.ToString()) && !propertyStorageFolder.ParentWeb.AllowUnsafeUpdates)
		{
			propertyStorageFolder.ParentWeb.AllowUnsafeUpdates = true;
			flag = true;
		}
		try
		{
			propertyStorageFolder.Update();
			propertyStorageFolder.ParentWeb.Update();
		}
		catch (UnauthorizedAccessException ex)
		{
			ULS.SendExceptionTag(2462614u, ULSCat.msoulscat_SPS_ProjectDiscovery, ex);
		}
		finally
		{
			if (flag)
			{
				propertyStorageFolder.ParentWeb.AllowUnsafeUpdates = false;
			}
		}
	}

	internal static ResultTableCollection DoSearchQueryWithFillin(string queryText, string fillInQueryText, string sortBy, string fillInSortBy)
	{
		int num = 0;
		ResultTableCollection resultTableCollection = DoSearchQuery(queryText, sortBy);
		ULSCat msoulscat_SPS_ProjectDiscovery = ULSCat.msoulscat_SPS_ProjectDiscovery;
		ULSTraceLevel level = ULSTraceLevel.VerboseEx;
		checked
		{
			if (resultTableCollection != null)
			{
				foreach (ResultTable item in resultTableCollection.Filter("TableType", KnownTableTypes.RelevantResults))
				{
					num += item.TotalRows;
				}
			}
			ULS.SendTraceTag(2404873u, msoulscat_SPS_ProjectDiscovery, level, "DoSearchQueryWithFillin: main query returned no results");
			if (num == 0 && !string.IsNullOrEmpty(fillInQueryText))
			{
				resultTableCollection = DoSearchQuery(fillInQueryText, fillInSortBy);
				if (resultTableCollection != null && ULS.ShouldTrace(msoulscat_SPS_ProjectDiscovery, level))
				{
					foreach (ResultTable item2 in resultTableCollection.Filter("TableType", KnownTableTypes.RelevantResults))
					{
						num += item2.TotalRows;
					}
				}
			}
			ULS.SendTraceTag(2404874u, msoulscat_SPS_ProjectDiscovery, level, "DoSearchQueryWithFillin: relevant results count {0}", num);
			return resultTableCollection;
		}
	}

	internal static ResultTableCollection DoSearchQuery(string queryText, string sortBy)
	{
		KeywordQuery keywordQuery = new KeywordQuery(SPContext.Current.Web);
		keywordQuery.QueryText = queryText;
		keywordQuery.ClientType = "ObjectModel1";
		QueryProperties queryProperties = keywordQuery.QueryProperties;
		ResultTableCollection value = null;
		queryProperties.BypassResultTypes = true;
		queryProperties.EnableInterleaving = false;
		keywordQuery.SelectProperties.Clear();
		string[] selectProperties = _selectProperties;
		foreach (string value2 in selectProperties)
		{
			keywordQuery.SelectProperties.Add(value2);
		}
		queryProperties.SourceId = new Guid("8413CD39-2156-4E00-B54D-11EFD9ABDB89");
		if (!string.IsNullOrEmpty(sortBy))
		{
			if (sortBy.Equals("recommendedForRankingModel", StringComparison.OrdinalIgnoreCase))
			{
				keywordQuery.RankingModelId = "9E09F192-E036-422F-AD3B-534574E8F894";
			}
			else
			{
				keywordQuery.SortList.Add(sortBy, SortDirection.Descending);
			}
		}
		string text = "defaultQueryGroup";
		Dictionary<string, ResultTableCollection> dictionary = null;
		try
		{
			SearchExecutor searchExecutor = new SearchExecutor();
			dictionary = searchExecutor.ExecuteQueries_Client(new string[1] { text }, new KeywordQuery[1] { keywordQuery }, handleExceptions: false);
			dictionary.TryGetValue(text, out value);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1880930u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, "DoSearchQuery: error - " + ex.ToString());
		}
		return value;
	}

	private static string JavaScriptSerialize<T>(T value)
	{
		string result = "";
		JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
		try
		{
			result = javaScriptSerializer.Serialize(value);
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(877724u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, "error serializing " + typeof(T).ToString() + ": " + ex.ToString());
		}
		catch (InvalidOperationException ex2)
		{
			ULS.SendTraceTag(877725u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, "error deserializing " + typeof(T).ToString() + ": " + ex2.ToString());
		}
		return result;
	}

	private static T JavaScriptDeserialize<T>(string valueSerialized)
	{
		T result = default(T);
		JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
		try
		{
			result = javaScriptSerializer.Deserialize<T>(valueSerialized);
			return result;
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(786641u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Verbose, "error deserializing " + typeof(T).ToString() + ": " + ex.ToString());
		}
		catch (InvalidOperationException ex2)
		{
			ULS.SendTraceTag(786642u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, "error deserializing " + typeof(T).ToString() + ": " + ex2.ToString());
		}
		catch (MissingMethodException ex3)
		{
			ULS.SendTraceTag(1709337u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, "error deserializing " + typeof(T).ToString() + ": " + ex3.ToString());
		}
		return result;
	}

	private static string GetStringForCacheBlob(CacheBlob cacheBlob)
	{
		return SPHttpUtility.HtmlEncode(JavaScriptSerialize(cacheBlob));
	}

	private static CacheBlob GetCacheBlobForString(string cacheBlobString)
	{
		return JavaScriptDeserialize<CacheBlob>(SPHttpUtility.HtmlDecode(cacheBlobString));
	}

	private static void CheckFormDigestAndThrowOnFailure()
	{
		if (CurrentWeb == null)
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentCulture, "CheckFormDigestAndThrowOnFailure: current web null"));
		}
		if (!CurrentWeb.ValidateFormDigest())
		{
			ULS.SendTraceTag(1652119u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, "CheckFormDigestAndThrowOnFailure: canary check failed");
			throw new SPException(SPResource.GetString(CultureInfo.CurrentCulture, "PageSecurityValidationFailed"));
		}
	}

	internal CacheBlob FetchCachedBlobForCurrentUser(ProjectDiscoveryCategory category, bool forceRefresh)
	{
		CacheBlob cacheBlob = null;
		string text = null;
		ULS.SendTraceTag(2373345u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.VerboseEx, "FetchCachedBlobForCurrentUser: category {0}, forceRefresh {1}", category, forceRefresh);
		if (!forceRefresh)
		{
			text = FetchStoredPropertyForCurrentUser(RecommendationCacheKey + "_" + category);
		}
		if (!string.IsNullOrEmpty(text))
		{
			cacheBlob = GetCacheBlobForString(text);
			if (cacheBlob != null && cacheBlob.DateCached < DateTime.UtcNow.AddDays(-7.0))
			{
				ULS.SendTraceTag(2373346u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.VerboseEx, "FetchCachedBlobForCurrentUser: blob expired");
				cacheBlob = null;
			}
			else if (cacheBlob != null)
			{
				ULS.SendTraceTag(2373347u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.VerboseEx, "FetchCachedBlobForCurrentUser: blob is fresh");
			}
		}
		if (cacheBlob == null)
		{
			cacheBlob = new CacheBlob();
			cacheBlob.DateCached = new DateTime(0L, DateTimeKind.Utc);
			cacheBlob.QueryInfo = GetQueryInfoForCurrentUser(category);
			cacheBlob.Query = GetQueryForQueryInfo(cacheBlob.QueryInfo, isFillIn: false, out var sortBy);
			cacheBlob.FillInQuery = GetQueryForQueryInfo(cacheBlob.QueryInfo, isFillIn: true, out var sortBy2);
			ULS.SendTraceTag(2373376u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.VerboseEx, "FetchCachedBlobForCurrentUser: query {0}, fillin {1}, sortBy: {2}", cacheBlob.Query, cacheBlob.FillInQuery, sortBy);
			cacheBlob.SortBy = sortBy;
			cacheBlob.FillInSortBy = sortBy2;
			ResultTableCollection resultTableCollection = DoSearchQueryWithFillin(cacheBlob.Query, cacheBlob.FillInQuery, cacheBlob.SortBy, cacheBlob.FillInSortBy);
			if (resultTableCollection != null)
			{
				cacheBlob.Result = JsonUtility.SerializeToJson(resultTableCollection);
				SaveCachedBlobForCurrentUser(cacheBlob, category);
			}
		}
		return cacheBlob;
	}

	private string FetchStoredPropertyForCurrentUser(string key)
	{
		SPFolder propertyStorageFolder = PropertyStorageFolder;
		if (propertyStorageFolder == null)
		{
			return null;
		}
		Hashtable properties = propertyStorageFolder.Properties;
		if (properties == null)
		{
			ULS.SendTraceTag(1892627u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, "FetchStoredPropertyForCurrentUser: failed to fetch users folder property bag");
			return null;
		}
		if (properties.ContainsKey(key))
		{
			return properties[key] as string;
		}
		return null;
	}

	private static string AdjustKeyword(string keyword)
	{
		if (keyword == null)
		{
			return keyword;
		}
		char[] separator = new char[13]
		{
			'(', ')', '-', '+', '=', '{', '}', '"', '"', ':',
			'<', '>', '＂'
		};
		string[] value = keyword.Split(separator, StringSplitOptions.RemoveEmptyEntries);
		string text = string.Join(" ", value).Trim();
		if (text.Contains(" "))
		{
			text = '"' + text + '"';
		}
		if (text.Length > MaximumKeywordLength)
		{
			return null;
		}
		return text;
	}

	private static string AppendKeyword(string keyword, string keywords, int usedCharacters)
	{
		string result = keywords;
		if (keywords.Length > 1)
		{
			keywords += " OR ";
		}
		keywords += keyword;
		if (checked(keywords.Length + usedCharacters) >= MaximumQueryLength)
		{
			return result;
		}
		return keywords;
	}

	private string[] GetAcceptedTagsForCurrentUser(int remainingTagsCount, string kind, ref bool tagsExist)
	{
		UserProfile currentUserProfile = CurrentUserProfile;
		UserProfileValueCollection userProfileValueCollection = null;
		List<string> list = new List<string>();
		if (currentUserProfile == null)
		{
			return list.ToArray();
		}
		try
		{
			userProfileValueCollection = currentUserProfile[kind];
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(374945u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Verbose, "GetAcceptedTagsForCurrentUser - exception from column fetch: " + ex.ToString());
		}
		if (userProfileValueCollection == null)
		{
			return list.ToArray();
		}
		foreach (string item in userProfileValueCollection)
		{
			tagsExist = true;
			if (remainingTagsCount != 0)
			{
				string text = AdjustKeyword(item);
				if (!string.IsNullOrWhiteSpace(text))
				{
					remainingTagsCount = checked(remainingTagsCount - 1);
					list.Add(text);
				}
				continue;
			}
			break;
		}
		return list.ToArray();
	}

	private string[] GetSuggestedTagsForCurrentUser(int remainingTagsCount, ref bool tagsExist)
	{
		UserProfile currentUserProfile = CurrentUserProfile;
		SuggestionManager suggestionManager = null;
		if (currentUserProfile == null)
		{
			return new string[0];
		}
		try
		{
			suggestionManager = currentUserProfile.Suggestions;
		}
		catch (UnauthorizedAccessException ex)
		{
			ULS.SendTraceTag(374947u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Verbose, "GetSuggestedTagsForCurrentUser - exception fetching userProfile.Suggestions: " + ex.ToString());
			return new string[0];
		}
		if (suggestionManager == null)
		{
			ULS.SendTraceTag(374976u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, "GetSuggestedTagsForCurrentUser - user profile has no suggestion manager");
			return new string[0];
		}
		Suggestion[] suggestions = suggestionManager.GetSuggestions(SuggestionType.Keyword, SuggestionStatus.Suggested);
		List<string> list = new List<string>();
		Suggestion[] array = suggestions;
		foreach (Suggestion suggestion in array)
		{
			tagsExist = true;
			if (remainingTagsCount == 0)
			{
				break;
			}
			string text = AdjustKeyword(suggestion.Value);
			if (!string.IsNullOrWhiteSpace(text))
			{
				list.Add(text);
				remainingTagsCount = checked(remainingTagsCount - 1);
			}
		}
		return list.ToArray();
	}

	internal bool StopFollowing(Uri uri)
	{
		if (uri == null || string.IsNullOrWhiteSpace(uri.ToString()))
		{
			ULS.SendTraceTag(1652120u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, "StopFollowing: invalid url");
			return false;
		}
		ULS.SendTraceTag(2373378u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.VerboseEx, "StopFollowing: {0}", uri);
		UserProfile currentUserProfile = CurrentUserProfile;
		if (currentUserProfile == null)
		{
			ULS.SendTraceTag(1652121u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, "StopFollowing: failed to find user profile");
			return false;
		}
		CheckFormDigestAndThrowOnFailure();
		FollowedContent followedContent = new FollowedContent(currentUserProfile);
		try
		{
			followedContent.StopFollowing(uri);
		}
		catch (FollowedContentException ex)
		{
			if (ex.ErrorCode != 4)
			{
				ULS.SendTraceTag(2214094u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, "StopFollowing: caught " + ex.ToString());
				return false;
			}
		}
		return true;
	}

	internal bool Follow(Uri uri)
	{
		if (uri == null || string.IsNullOrWhiteSpace(uri.ToString()))
		{
			ULS.SendTraceTag(1652123u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, "Follow: invalid url");
			return false;
		}
		ULS.SendTraceTag(2373379u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.VerboseEx, "Follow: {0}", uri);
		UserProfile currentUserProfile = CurrentUserProfile;
		if (currentUserProfile == null)
		{
			ULS.SendTraceTag(1652124u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, "Follow: failed to find user profile");
			return false;
		}
		CheckFormDigestAndThrowOnFailure();
		FollowedContent followedContent = new FollowedContent(currentUserProfile);
		FollowedItemData data = new FollowedItemData(new Dictionary<string, object>());
		try
		{
			followedContent.Follow(uri, data);
		}
		catch (FollowedContentException ex)
		{
			if (ex.ErrorCode != 3)
			{
				ULS.SendTraceTag(2214095u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Medium, "Follow: caught " + ex.ToString());
				return false;
			}
		}
		return true;
	}

	private string[] GetFollowedUrlsForCurrentUser()
	{
		UserProfile currentUserProfile = CurrentUserProfile;
		if (currentUserProfile == null)
		{
			return new string[0];
		}
		if (PersonalSite == null)
		{
			return new string[0];
		}
		FollowedContent followedContent = new FollowedContent(currentUserProfile);
		FollowedItem[] array = new FollowedItem[0];
		try
		{
			array = followedContent.GetItems(FollowedContentQueryOptions.All, -1);
		}
		catch (SocialDataStoreException ex)
		{
			ULS.SendTraceTag(1070881u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Verbose, "GetItems threw " + ex.ToString());
			return new string[0];
		}
		string[] array2 = new string[array.Length];
		for (int i = 0; i < array.Length; i = checked(i + 1))
		{
			string absoluteUri = array[i].Url.AbsoluteUri;
			array2[i] = absoluteUri;
			if (string.IsNullOrWhiteSpace(array2[i]))
			{
				ULS.SendTraceTag(877726u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Verbose, "null followedItem location");
			}
		}
		return array2;
	}

	private ProjectDiscoveryQueryInfo GetQueryInfoForCurrentUser(ProjectDiscoveryCategory category)
	{
		string[] array = new string[0];
		string[] array2 = array;
		string[] array3 = array;
		int num = 6;
		string[] followedUrlsForCurrentUser = GetFollowedUrlsForCurrentUser();
		bool tagsExist = false;
		array2 = GetAcceptedTagsForCurrentUser(num, ProfileInterestTagsString, ref tagsExist);
		checked
		{
			array3 = GetSuggestedTagsForCurrentUser(num - array2.Length, ref tagsExist);
			array = GetAcceptedTagsForCurrentUser(num - array2.Length - array3.Length, ProfileExpertiseTagsString, ref tagsExist);
			bool queryInfoExists = tagsExist || followedUrlsForCurrentUser.Length > 0;
			ULS.SendTraceTag(2373380u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.VerboseEx, "GetQueryInfoForCurrentUser: tagsExist {0}, interests [{1}], suggested [{2}], expertise [{3}], followedUrls {4}", tagsExist, string.Join(" - ", array2), string.Join(" - ", array3), string.Join(" - ", array), followedUrlsForCurrentUser.Length);
			ProjectDiscoveryQueryInfo projectDiscoveryQueryInfo = new ProjectDiscoveryQueryInfo();
			projectDiscoveryQueryInfo.Category = category;
			projectDiscoveryQueryInfo.QueryInfoExists = queryInfoExists;
			projectDiscoveryQueryInfo.ExpertiseTags = array;
			projectDiscoveryQueryInfo.InterestTags = array2;
			projectDiscoveryQueryInfo.SuggestedTags = array3;
			projectDiscoveryQueryInfo.FollowedUrls = followedUrlsForCurrentUser;
			return projectDiscoveryQueryInfo;
		}
	}

	private static QueryType GetQueryTypeForQueryInfo(ProjectDiscoveryQueryInfo queryInfo, bool isFillIn)
	{
		QueryType queryType = QueryType.None;
		if (queryInfo.Category == ProjectDiscoveryCategory.Site)
		{
			queryType |= QueryType.Site;
		}
		if (queryInfo.ExpertiseTags.Length > 0 || queryInfo.SuggestedTags.Length > 0 || queryInfo.InterestTags.Length > 0)
		{
			queryType |= QueryType.Keywords;
		}
		if (queryInfo.FollowedUrls.Length > 0)
		{
			queryType |= QueryType.FollowedItems;
		}
		if (isFillIn)
		{
			queryType |= QueryType.FillIn;
		}
		return queryType;
	}

	private string GetQueryForQueryInfo(ProjectDiscoveryQueryInfo queryInfo, bool isFillIn, out string sortBy)
	{
		string newValue = "500";
		string newValue2 = "3";
		string newValue3 = CurrentUserProfile.DisplayName.ToString();
		string newValue4 = CurrentUserProfile.ID.ToString();
		string newValue5 = CategoryFilterStrings[(int)queryInfo.Category];
		string text = "";
		string text2 = "";
		string text3 = "";
		string text4 = "";
		QueryType queryTypeForQueryInfo = GetQueryTypeForQueryInfo(queryInfo, isFillIn);
		string text5 = QueryTemplates[(int)queryTypeForQueryInfo];
		sortBy = SortTemplates[(int)queryTypeForQueryInfo];
		if (string.IsNullOrEmpty(text5))
		{
			sortBy = null;
			return null;
		}
		StringBuilder stringBuilder = new StringBuilder(text5);
		stringBuilder.Replace("{tc}", newValue5);
		stringBuilder.Replace("{vr}", newValue2);
		stringBuilder.Replace("{mb}", newValue3);
		stringBuilder.Replace("{fr}", newValue4);
		stringBuilder.Replace("{cb}", newValue);
		checked
		{
			int num = stringBuilder.ToString().Count((char c) => c == '{') * 4;
			int num2 = stringBuilder.Length - num;
			List<string> list = new List<string>(queryInfo.ExpertiseTags);
			list.AddRange(queryInfo.InterestTags);
			list.AddRange(queryInfo.SuggestedTags);
			if (text5.Contains("{rf}"))
			{
				bool flag = text5.Contains("{r2}");
				string[] followedUrls = queryInfo.FollowedUrls;
				foreach (string text6 in followedUrls)
				{
					text = AppendKeyword(RecommendedForManagedProperty + "\"" + text6 + "\"", text, num2 + text2.Length);
					if (flag)
					{
						text2 = AppendKeyword(RecommendedForManagedProperty + "\"" + text6 + "\"", text2, num2 + text.Length);
					}
				}
				num2 += text.Length;
				num2 += text2.Length;
			}
			if (text5.Contains("{kw}"))
			{
				bool flag2 = text5.Contains("{k2}");
				foreach (string item in list)
				{
					text3 = AppendKeyword(item, text3, num2 + text4.Length);
					if (flag2)
					{
						text4 = AppendKeyword(item, text4, num2 + text3.Length);
					}
				}
				num2 += text3.Length;
				num2 += text4.Length;
			}
			stringBuilder.Replace("{rf}", text);
			stringBuilder.Replace("{r2}", text2);
			stringBuilder.Replace("{kw}", text3);
			stringBuilder.Replace("{k2}", text4);
			string text7 = " XRANK(cb={cb}) ()";
			text7 = text7.Replace("{cb}", newValue);
			stringBuilder.Replace(text7, "");
			return stringBuilder.ToString();
		}
	}

	internal static string GetCategoryStringFromPage(Page page)
	{
		if (page != null && page.Request != null)
		{
			string category = page.Request.Params.Get(CategoryUrlArgument);
			return VerifyCategoryString(category);
		}
		return null;
	}

	internal static string VerifyCategoryString(string category)
	{
		string result = CategoryStrings[1];
		if (string.IsNullOrEmpty(category))
		{
			return result;
		}
		for (int i = 0; i < _categoryStrings.Length; i = checked(i + 1))
		{
			if (category.Equals(_categoryStrings[i], StringComparison.CurrentCultureIgnoreCase))
			{
				return _categoryStrings[i];
			}
		}
		return result;
	}

	internal static string GetDescriptionResourceForMode(ProjectDisplayMode mode)
	{
		return string.Format(CultureInfo.InvariantCulture, DescriptionResourceString, new object[1] { mode.ToString() });
	}

	internal static string GetTitleResourceForModeAndCategory(ProjectDisplayMode mode, string categoryName)
	{
		return string.Format(CultureInfo.InvariantCulture, TitleResourceString, new object[2]
		{
			mode.ToString(),
			categoryName
		});
	}

	internal static string GetDescriptionForMode(ProjectDisplayMode mode)
	{
		string descriptionResourceForMode = GetDescriptionResourceForMode(mode);
		return SPUtility.GetLocalizedString(descriptionResourceForMode, null, checked((uint)CultureInfo.CurrentUICulture.LCID));
	}

	internal static string GetTitleForModeAndCategory(ProjectDisplayMode mode, string categoryName)
	{
		string titleResourceForModeAndCategory = GetTitleResourceForModeAndCategory(mode, categoryName);
		return SPUtility.GetLocalizedString(titleResourceForModeAndCategory, null, checked((uint)CultureInfo.CurrentUICulture.LCID));
	}

	internal static ProjectDiscoveryCategory GetCategoryFromString(string input)
	{
		ProjectDiscoveryCategory result = ProjectDiscoveryCategory.Site;
		if (string.IsNullOrEmpty(input))
		{
			return result;
		}
		for (int i = 0; i < _categoryStrings.Length; i = checked(i + 1))
		{
			if (input.Equals(_categoryStrings[i], StringComparison.CurrentCultureIgnoreCase))
			{
				return (ProjectDiscoveryCategory)i;
			}
		}
		return result;
	}
}
