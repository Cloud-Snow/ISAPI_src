using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using System.Timers;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class UserContextManagement
{
	internal const double DEFAULT_CACHE_TIMEOUT = 21600000.0;

	private const double SSA_PROPERTIES_CACHE_TIME = 120000.0;

	private const string DEFAULT_USER_PROPERTIES_FOR_CONTEXT = "SPS-Location,SPS-Responsibility";

	private SearchServiceApplication searchApplication;

	private SearchServiceApplicationProxy searchApplicationProxy;

	private UserProfileManager um;

	private static Dictionary<string, Microsoft.Office.Server.Search.Administration.UserContextManagement> instances;

	private static object instancesDictionaryCreatorLock;

	private static object instancesLock;

	private Microsoft.Office.Server.Search.Administration.UserContextCache cache;

	private double currentTimeout = 21600000.0;

	private System.Timers.Timer propertiesSynchTimer;

	private string CONTEXT_KEYWORD_PROPERTIES = "CONTEXT_KEYWORD_PROPERTIES";

	private static object InstancesDictionaryCreatorLock
	{
		get
		{
			if (instancesDictionaryCreatorLock == null)
			{
				object value = new object();
				Interlocked.CompareExchange(ref instancesDictionaryCreatorLock, value, null);
			}
			return instancesDictionaryCreatorLock;
		}
	}

	private static object InstancesLock
	{
		get
		{
			if (instancesLock == null)
			{
				object value = new object();
				Interlocked.CompareExchange(ref instancesLock, value, null);
			}
			return instancesLock;
		}
	}

	internal static string DefaultUserContextProperites => "SPS-Location,SPS-Responsibility";

	internal static Dictionary<string, Microsoft.Office.Server.Search.Administration.UserContextManagement> Instances
	{
		get
		{
			lock (InstancesDictionaryCreatorLock)
			{
				if (instances == null)
				{
					instances = new Dictionary<string, Microsoft.Office.Server.Search.Administration.UserContextManagement>();
				}
			}
			return instances;
		}
	}

	private UserProfileManager UserProfileManager
	{
		get
		{
			string name = "UserContextManagement::UserProfileManager";
			using (new SPMonitoredScope(name))
			{
				if (um == null)
				{
					SPServiceContext current = SPServiceContext.Current;
					if (current != null)
					{
						um = new UserProfileManager(current, IgnoreUserPrivacy: true);
					}
				}
				return um;
			}
		}
	}

	private string[] UserContextPropertyNames => InternalGetUserContextPropertyNames().Split(',');

	internal List<Property> UserContextProperties
	{
		get
		{
			List<Property> list = null;
			if (cache != null)
			{
				list = cache.GetObject(CONTEXT_KEYWORD_PROPERTIES) as List<Property>;
			}
			if (list == null)
			{
				list = new List<Property>();
				string[] userContextPropertyNames = UserContextPropertyNames;
				string[] array = userContextPropertyNames;
				foreach (string text in array)
				{
					UserProfileManager userProfileManager = UserProfileManager;
					if (userProfileManager == null)
					{
						continue;
					}
					try
					{
						Property propertyByName = userProfileManager.Properties.GetPropertyByName(text);
						if (propertyByName != null)
						{
							list.Add(propertyByName);
						}
					}
					catch (PropertyNotDefinedException ex)
					{
						ULS.SendTraceTag(1731487848u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Monitorable, "UserContextManagement::UserContextProperties--Property not found: {0}. Ex: {1}", text, ex);
					}
				}
				if (cache != null)
				{
					cache.Add(CONTEXT_KEYWORD_PROPERTIES, list);
				}
			}
			return list;
		}
	}

	private double CacheTimeout
	{
		get
		{
			return currentTimeout;
		}
		set
		{
			currentTimeout = value;
		}
	}

	private static double SecondsToNextFullUpdateMinute => 120.0 - (double)DateTime.Now.Second;

	internal static Microsoft.Office.Server.Search.Administration.UserContextManagement GetInstance(SearchServiceApplicationProxy searchAppProxy)
	{
		ULS.SendTraceTag(1719034672u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Enter UserContextManagement::GetInstance({0})", searchAppProxy);
		if (searchAppProxy == null)
		{
			throw new ArgumentNullException("searchAppProxy");
		}
		string name = string.Concat("UserContextManagement::GetInstance(", searchAppProxy, ")");
		using (new SPMonitoredScope(name))
		{
			string key = CreateKey(searchAppProxy);
			lock (InstancesLock)
			{
				Microsoft.Office.Server.Search.Administration.UserContextManagement value = null;
				if (!Instances.TryGetValue(key, out value))
				{
					ULS.SendTraceTag(1719034673u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "UserContextManagement::New Instance with for {0}. Not existing yet!", searchAppProxy);
					value = new Microsoft.Office.Server.Search.Administration.UserContextManagement(searchAppProxy);
					Instances.Add(key, value);
				}
				CheckAndUpdateCacheTimeoutIfNeeded(value);
				value.searchApplicationProxy = searchAppProxy;
				return value;
			}
		}
	}

	internal static Microsoft.Office.Server.Search.Administration.UserContextManagement GetInstance(SearchServiceApplication searchApp)
	{
		ULS.SendTraceTag(1719034674u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Enter UserContextManagement::GetInstance({0})", searchApp);
		if (searchApp == null)
		{
			throw new ArgumentNullException("searchApp");
		}
		string name = string.Concat("UserContextManagement::GetInstance(", searchApp, ")");
		using (new SPMonitoredScope(name))
		{
			string key = CreateKey(searchApp);
			lock (InstancesLock)
			{
				Microsoft.Office.Server.Search.Administration.UserContextManagement value = null;
				if (!Instances.TryGetValue(key, out value))
				{
					ULS.SendTraceTag(1719034675u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "UserContextManagement::New Instance with for {0}. Not existing yet!", searchApp);
					value = new Microsoft.Office.Server.Search.Administration.UserContextManagement(searchApp);
					Instances.Add(key, value);
				}
				value.searchApplication = searchApp;
				return value;
			}
		}
	}

	private static void CheckAndUpdateCacheTimeoutIfNeeded(Microsoft.Office.Server.Search.Administration.UserContextManagement cmreturn)
	{
		double num = cmreturn.ReadCacheTimeout();
		if (num == cmreturn.CacheTimeout)
		{
			return;
		}
		ULS.SendTraceTag(1719034676u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "UserContextManagement::Cache timeout changed. Updating cache! Was {0}. Now {1}. ", cmreturn.CacheTimeout, num);
		if (cmreturn.cache == null && num > 0.0)
		{
			cmreturn.CacheTimeout = num;
			cmreturn.InitCacheAndUpdateTimer();
		}
		else if (cmreturn.cache != null && num <= 0.0)
		{
			cmreturn.cache = null;
		}
		else if (cmreturn.cache != null && num > 0.0)
		{
			if (num < cmreturn.CacheTimeout)
			{
				cmreturn.cache.Clear();
			}
			cmreturn.cache.DefaultCacheItemExpirationInMilliSeconds = cmreturn.CacheTimeout;
		}
		cmreturn.CacheTimeout = num;
	}

	private static string CreateKey(SearchServiceApplication searchApp)
	{
		return searchApp.Id.ToString();
	}

	private static string CreateKey(SearchServiceApplicationProxy searchAppProxy)
	{
		return searchAppProxy.Id.ToString();
	}

	public void CleanCache()
	{
		if (cache != null)
		{
			cache.Clear();
		}
	}

	private UserContextManagement(SearchServiceApplicationProxy searchAppProxy)
	{
		string name = string.Format(CultureInfo.InvariantCulture, "UserContextManagement::Construct({0})", new object[1] { searchAppProxy });
		using (new SPMonitoredScope(name))
		{
			searchApplicationProxy = searchAppProxy;
			InitCacheAndUpdateTimer();
		}
	}

	private UserContextManagement(SearchServiceApplication searchApp)
	{
		string name = string.Format(CultureInfo.InvariantCulture, "UserContextManagement::Construct({0})", new object[1] { searchApp });
		using (new SPMonitoredScope(name))
		{
			searchApplication = searchApp;
		}
	}

	private void InitCacheAndUpdateTimer()
	{
		ULS.SendTraceTag(1719034677u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "UserContextManagement::InitCacheAndUpdateTimer Create Cache with timeout {0}", CacheTimeout);
		cache = new Microsoft.Office.Server.Search.Administration.UserContextCache(CacheTimeout);
		SetupPropertiesSynchTimer();
	}

	private string CachedUserProperties(string userName)
	{
		return ((cache == null) ? null : cache[userName]) as string;
	}

	internal string GetUserContextURLParameter(UserProfile user)
	{
		if (Microsoft.Office.Server.Search.WebControls.SearchCommon.IsUserAnonymous)
		{
			ULS.SendTraceTag(1731292515u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "UserContextManagement::GetUserContextURLParameterInternal - Current user is anonymous.");
			return string.Empty;
		}
		if (user == null)
		{
			return string.Empty;
		}
		string name = string.Format(CultureInfo.InvariantCulture, "UserContextManagement::GetUserContextURLParameter({0})", new object[1] { user.ID.ToString() });
		using (new SPMonitoredScope(name))
		{
			string text = CachedUserProperties(user.ID.ToString());
			if (text == null)
			{
				ULS.SendTraceTag(1719034678u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "UserContextManagement::GetUserContextURLParameter -> Parameter not in cache!");
				text = GetUserContextURLParameterInternal(user);
				if (cache != null)
				{
					cache.Add(user.ID.ToString(), text);
				}
			}
			return text;
		}
	}

	internal string GetUserContextURLParameter(Guid userGuid)
	{
		if (Microsoft.Office.Server.Search.WebControls.SearchCommon.IsUserAnonymous)
		{
			ULS.SendTraceTag(1731292516u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "UserContextManagement::GetUserContextURLParameterInternal - Current user is anonymous.");
			return string.Empty;
		}
		if (userGuid == Guid.Empty)
		{
			return string.Empty;
		}
		string name = string.Format(CultureInfo.InvariantCulture, "UserContextManagement::GetUserContextURLParameter({0})", new object[1] { userGuid.ToString() });
		using (new SPMonitoredScope(name))
		{
			string text = CachedUserProperties(userGuid.ToString());
			if (text == null)
			{
				ULS.SendTraceTag(1731292517u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "UserContextManagement::GetUserContextURLParameter -> Parameter not in cache!");
				UserProfile currentUserProfile = Microsoft.Office.Server.Search.WebControls.SearchCommon.CurrentUserProfile;
				if (currentUserProfile != null && currentUserProfile.ID == userGuid)
				{
					text = GetUserContextURLParameterInternal(currentUserProfile);
					if (cache != null)
					{
						cache.Add(currentUserProfile.ID.ToString(), text);
					}
				}
				else
				{
					text = string.Empty;
				}
			}
			return text;
		}
	}

	internal string GetUserContextURLParameterInternal(UserProfile up)
	{
		StringBuilder stringBuilder = new StringBuilder();
		string name = string.Format(CultureInfo.InvariantCulture, "UserContextManagement::GetUserContextURLParameterInternal({0})", new object[1] { up });
		using (new SPMonitoredScope(name))
		{
			try
			{
				string text = null;
				string[] userContextPropertyNames = UserContextPropertyNames;
				foreach (string text2 in userContextPropertyNames)
				{
					try
					{
						text = string.Empty;
						if (text2 != null)
						{
							text = text2.Trim();
						}
						if (up != null && up[text] != null)
						{
							UserProfileValueCollection userProfileValueCollection = up[text];
							string text3 = "";
							string value = userProfileValueCollection.Value as string;
							if (userProfileValueCollection.ProfileSubtypeProperty.CoreProperty.IsMultivalued)
							{
								text3 = userProfileValueCollection.ProfileSubtypeProperty.CoreProperty.Separator switch
								{
									MultiValueSeparator.Semicolon => ";", 
									MultiValueSeparator.Comma => ",", 
									MultiValueSeparator.Newline => "\n", 
									_ => "", 
								};
								StringBuilder stringBuilder2 = new StringBuilder();
								bool flag = false;
								foreach (object item in userProfileValueCollection)
								{
									if (item != null)
									{
										if (flag)
										{
											stringBuilder2.Append(text3);
										}
										stringBuilder2.Append(item as string);
										flag = true;
									}
								}
								value = stringBuilder2.ToString();
							}
							stringBuilder.Append(text + ":" + text3 + ":" + EscapeSpecialCharacters(value) + "|");
						}
						else
						{
							stringBuilder.Append(text + "::|");
						}
					}
					catch (PropertyNotDefinedException ex)
					{
						ULS.SendTraceTag(1731487845u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Monitorable, "Property (ManagedProperty): {0} does not exist in user profile. Ex: {1}", text, ex);
					}
				}
				return stringBuilder.ToString();
			}
			catch (ArgumentNullException ex2)
			{
				ULS.SendTraceTag(1731487846u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Monitorable, "Could not build User Context properties for user {0}. Ex: {1}", up?.ID.ToString(), ex2);
			}
			catch (ArgumentOutOfRangeException ex3)
			{
				ULS.SendTraceTag(1731487847u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Monitorable, "Could not build User Context properties for user {0}. Ex: {1}", up?.ID.ToString(), ex3);
			}
			return "";
		}
	}

	private static string EscapeSpecialCharacters(object value)
	{
		string text = value as string;
		if (string.IsNullOrEmpty(text))
		{
			return text;
		}
		return text.Trim().Replace("|", "\\|").Replace(":", "\\:");
	}

	private string InternalGetUserContextPropertyNames()
	{
		if (!(GetCachedSearchServiceAppProperty(FastServiceApplicationProperties.FASTSearchContextProperties) is string text) || string.IsNullOrEmpty(text.Trim()))
		{
			return "SPS-Location,SPS-Responsibility";
		}
		return text;
	}

	internal double ReadCacheTimeout()
	{
		if (GetCachedSearchServiceAppProperty(FastServiceApplicationProperties.FASTSearchContextCacheTimeout) is string text)
		{
			try
			{
				if (text.Trim().Length > 0)
				{
					double num = double.Parse(text, NumberFormatInfo.InvariantInfo);
					if (num > 0.0)
					{
						return num;
					}
				}
			}
			catch (FormatException ex)
			{
				ULS.SendTraceTag(1731487849u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Monitorable, "UserContextManagement::ReadCacheTimeout - Could not convert the configured value '" + ((text == null) ? string.Empty : ((text.Length < 100) ? text : (text.Substring(0, 99) + "..."))) + "' to a double value. Ex: {0}", ex);
			}
			catch (OverflowException ex2)
			{
				ULS.SendTraceTag(1731487850u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Monitorable, "USerContextManagement::ReadCacheTimeout - Could not convert the configured value '" + ((text == null) ? string.Empty : ((text.Length < 100) ? text : (text.Substring(0, 99) + "..."))) + "' to a double value. Ex: {0}", ex2);
			}
		}
		return CacheTimeout;
	}

	private void SetupPropertiesSynchTimer()
	{
		double secondsToNextFullUpdateMinute = SecondsToNextFullUpdateMinute;
		ULS.SendTraceTag(1719034679u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "UserContextManagement::SetupPropertiesSynchTimer - Sync SSA properties in {0}ms again.", 1000.0 * secondsToNextFullUpdateMinute);
		if (propertiesSynchTimer != null)
		{
			propertiesSynchTimer.Stop();
			propertiesSynchTimer = null;
		}
		propertiesSynchTimer = new System.Timers.Timer(1000.0 * secondsToNextFullUpdateMinute);
		propertiesSynchTimer.Elapsed += PropertiesSynchTimer_Elapsed;
		propertiesSynchTimer.Start();
	}

	private void PropertiesSynchTimer_Elapsed(object sender, ElapsedEventArgs e)
	{
		string name = "UserContextManagement::PropertiesSynchTimer_Elapsed - Updating properties!";
		using (new SPMonitoredScope(name))
		{
			if (propertiesSynchTimer == null)
			{
				return;
			}
			propertiesSynchTimer.Enabled = false;
			if (cache == null)
			{
				ULS.SendTraceTag(1719034680u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "UserContextManagement::PropertiesSynchTimer_Elapsed -> Cache not available anymore! Not updating properties anymore!");
				propertiesSynchTimer = null;
				return;
			}
			RefreshConfigProperties();
			ULS.SendTraceTag(1719034681u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "UserContextManagement::PropertiesSynchTimer_Elapsed -> Do next update in {0}s", SecondsToNextFullUpdateMinute);
			propertiesSynchTimer.Interval = 1000.0 * SecondsToNextFullUpdateMinute;
			propertiesSynchTimer.Start();
		}
		LogCacheStatistics();
	}

	private void LogCacheStatistics()
	{
		if (cache != null)
		{
			long cacheMisses = cache.CacheMisses;
			long cacheHits = cache.CacheHits;
			ULS.SendTraceTag(1719034928u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "UserContextManagement::LogCacheStatistics Cache -> Entries:{0} Hits:{1} Misses:{2}", cache.Count, cacheHits, cacheMisses);
		}
	}

	private void RefreshConfigProperties()
	{
		string name = "Enter UserContextManagement::RefreshConfigProperties";
		using (new SPMonitoredScope(name))
		{
			if (cache == null)
			{
				return;
			}
			ULS.SendTraceTag(1719034929u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Enter UserContextManagement::Cache is existing. Update Cache with FAST properites from SSA");
			string[] names = Enum.GetNames(typeof(FastServiceApplicationProperties));
			if (searchApplication != null)
			{
				string[] array = names;
				foreach (string text in array)
				{
					cache.Add(text, GetFSSearchServiceApplicationProperty(text, string.Empty), 120000.0);
				}
				return;
			}
			Dictionary<string, string> propertyBag = searchApplicationProxy.GetSearchServiceApplicationInfo().PropertyBag;
			string[] array2 = names;
			foreach (string text2 in array2)
			{
				cache.Add(text2, GetFSSearchServiceApplicationProxyProperty(propertyBag, text2, string.Empty), 120000.0);
			}
		}
	}

	private static object GetFSSearchServiceApplicationProxyProperty(Dictionary<string, string> bag, string property, object defaultValue)
	{
		if (bag == null)
		{
			return defaultValue;
		}
		string value = null;
		if (bag.TryGetValue(property, out value))
		{
			return value;
		}
		return defaultValue;
	}

	private object GetFSSearchServiceApplicationProperty(string property, object defaultValue)
	{
		if (searchApplication != null)
		{
			if (searchApplication.Properties.ContainsKey(property))
			{
				object obj = searchApplication.Properties[property];
				if (obj != null)
				{
					return obj;
				}
			}
		}
		else if (searchApplicationProxy != null)
		{
			Dictionary<string, string> propertyBag = searchApplicationProxy.GetSearchServiceApplicationInfo().PropertyBag;
			string value = null;
			if (propertyBag.TryGetValue(property, out value))
			{
				return value;
			}
		}
		return defaultValue;
	}

	internal object GetCachedSearchServiceAppProperty(FastServiceApplicationProperties key)
	{
		string text = string.Format(CultureInfo.InvariantCulture, "UserContextManagement::GetCachedSearchServiceAppProperty({0})", new object[1] { key });
		using (new SPMonitoredScope(text))
		{
			string propertyString = Microsoft.Office.Server.Search.Administration.FastServiceApplicationPropertiesHelper.GetPropertyString(key);
			object obj = null;
			if (cache != null)
			{
				obj = cache.GetObject(propertyString);
			}
			if (obj == null)
			{
				ULS.SendTraceTag(1719034930u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, text + " -> Not in cache! getting from SSA/SSA-Proxy!");
				if (cache != null)
				{
					RefreshConfigProperties();
					obj = cache.GetObject(propertyString);
				}
				else
				{
					obj = GetFSSearchServiceApplicationProperty(propertyString, "");
				}
				if (cache != null)
				{
					if (obj != null)
					{
						cache.Add(propertyString, obj, 120000.0);
					}
					else
					{
						obj = "";
						cache.Add(propertyString, obj, 120000.0);
					}
				}
				return obj;
			}
			return obj;
		}
	}
}
