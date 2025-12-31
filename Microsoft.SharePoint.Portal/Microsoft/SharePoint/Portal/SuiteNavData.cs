using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.Script.Serialization;
using System.Xml;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Social;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.IdentityModel.OAuth2;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal;

[ClientCallableType(Name = "SuiteNavData", ServerTypeId = "{A99D91AE-FED7-4A8B-A210-B8EF5F8261DB}", ClientLibraryTargets = ClientLibraryTargets.RESTful)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal static class SuiteNavData
{
	private class SuiteData
	{
		public bool DoNotCache { get; set; }

		public SuiteNavBarData NavBarData { get; set; }

		public int SPSuiteVersion { get; set; }

		public SuiteData()
		{
			SPSuiteVersion = 2;
			NavBarData = new SuiteNavBarData();
		}
	}

	private class SuiteNavBarData
	{
		public SuiteNavLink AboutMeLink { get; set; }

		public string ClientData { get; set; }

		public string CurrentMainLinkElementID { get; set; }

		public SuiteNavLink[] CurrentWorkloadHelpSubLinks { get; set; }

		public SuiteNavLink[] CurrentWorkloadSettingsSubLinks { get; set; }

		public SuiteNavLink[] CurrentWorkloadUserSubLinks { get; set; }

		public SuiteNavLink HelpLink { get; set; }

		public bool IsAuthenticated { get; set; }

		public SuiteNavLink SignOutLink { get; set; }

		public Dictionary<string, string> StringsOverride { get; set; }

		public string UserDisplayName { get; set; }

		public List<SuiteNavLink> WorkloadLinks { get; set; }
	}

	private const int defaultSuiteVersion = 2;

	private static readonly string OnPremVer = OfficeVersion.FullBuildVersion;

	private static bool IsAuthenticated
	{
		get
		{
			if (HttpContext.Current != null && HttpContext.Current.User != null && HttpContext.Current.User.Identity != null)
			{
				return HttpContext.Current.User.Identity.IsAuthenticated;
			}
			return false;
		}
	}

	private static void GetHybridRemoteHostURLs(out string remoteDocumentsHostUrl, out string remoteSitesHostUrl)
	{
		remoteDocumentsHostUrl = null;
		remoteSitesHostUrl = null;
		if (ServerApplication.IsSPO || !IsAuthenticated)
		{
			return;
		}
		try
		{
			UserProfile userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
			if (userProfile == null)
			{
				return;
			}
			Uri hybridRemotePersonalSiteHostUrl = userProfile.HybridRemotePersonalSiteHostUrl;
			if (hybridRemotePersonalSiteHostUrl != null)
			{
				remoteDocumentsHostUrl = UrlUtility.EnsureTrailingSlash(hybridRemotePersonalSiteHostUrl.ToString());
				if (userProfile.IsFollowingHybridSetting())
				{
					remoteSitesHostUrl = remoteDocumentsHostUrl;
				}
			}
		}
		catch (Exception)
		{
		}
	}

	private static List<SuiteNavLink> GenerateWorkloadLinks()
	{
		List<SuiteNavLink> list = new List<SuiteNavLink>(3);
		if (SocialControlHelper.CheckUserAccess)
		{
			SocialControlHelper.EnsureProfileUrlsCached();
			string mySiteHostURL = SocialControlHelper.MySiteHostURL;
			if (mySiteHostURL != null)
			{
				GetHybridRemoteHostURLs(out var remoteDocumentsHostUrl, out var remoteSitesHostUrl);
				SocialLinksData socialLinks = SocialLinksData.GetSocialLinks(mySiteHostURL, remoteDocumentsHostUrl, remoteSitesHostUrl);
				if (socialLinks != null)
				{
					if (Microsoft.Office.Server.Social.YammerSwitch.IsEnabled)
					{
						if (socialLinks.YammerUrl != null)
						{
							list.Add(new SuiteNavLink("ShellYammer", socialLinks.YammerText, null, socialLinks.YammerUrl));
						}
					}
					else if (socialLinks.NewsfeedUrl != null)
					{
						list.Add(new SuiteNavLink("ShellNewsfeed", socialLinks.NewsfeedText, null, socialLinks.NewsfeedUrl));
					}
					if (socialLinks.DocumentsUrl != null)
					{
						list.Add(new SuiteNavLink("ShellDocuments", socialLinks.DocumentsText, null, socialLinks.DocumentsUrl));
					}
					if (socialLinks.SitesUrl != null)
					{
						list.Add(new SuiteNavLink("ShellSites", socialLinks.SitesText, null, socialLinks.SitesUrl));
					}
				}
			}
		}
		return list;
	}

	private static SuiteData GenerateLocalSuiteData(string cultureName)
	{
		SuiteData suiteData = new SuiteData();
		SuiteNavBarData navBarData = suiteData.NavBarData;
		SuiteNavLink[] array = new SuiteNavLink[0];
		CultureInfo cultureInfo = null;
		if (!string.IsNullOrEmpty(cultureName) && (cultureInfo = CultureInfo.GetCultureInfo(cultureName)) != null && cultureInfo.TextInfo != null)
		{
			navBarData.ClientData = string.Format(CultureInfo.InvariantCulture, "{{\"IsRTL\":{0}, \"IsFallbackShell\":true}}", new object[1] { cultureInfo.TextInfo.IsRightToLeft ? "true" : "false" });
		}
		else
		{
			navBarData.ClientData = "{\"IsFallbackShell\":true}";
		}
		navBarData.CurrentMainLinkElementID = "ShellSharepoint";
		navBarData.CurrentWorkloadHelpSubLinks = array;
		navBarData.CurrentWorkloadSettingsSubLinks = array;
		navBarData.CurrentWorkloadUserSubLinks = array;
		navBarData.HelpLink = new SuiteNavLink("HelpLink");
		navBarData.IsAuthenticated = IsAuthenticated;
		SocialControlHelper.EnsureProfileUrlsCached();
		if (!string.IsNullOrEmpty(SocialControlHelper.MySiteHostURL))
		{
			string url = SPUrlUtility.CombineUrl(SocialControlHelper.MySiteHostURL, "person.aspx");
			navBarData.AboutMeLink = new SuiteNavLink("ShellAboutMe", StringResourceManager.GetString(LocStringId.MyProfileMenu_text15), null, url);
		}
		else
		{
			navBarData.AboutMeLink = null;
		}
		navBarData.SignOutLink = new SuiteNavLink("ShellSignout");
		navBarData.StringsOverride = null;
		navBarData.UserDisplayName = null;
		navBarData.WorkloadLinks = GenerateWorkloadLinks();
		return suiteData;
	}

	private static string SerializeSuiteData(SuiteData suiteData)
	{
		JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
		StringBuilder stringBuilder = new StringBuilder();
		javaScriptSerializer.Serialize(suiteData, stringBuilder);
		return stringBuilder.ToString();
	}

	private static SuiteData GenerateSuiteNavDataForLocalMySite(string cultureName, bool doNotCache)
	{
		SuiteData suiteData = null;
		using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("GenerateSuiteNavDataForLocalMySite", TaggingUtilities.ReserveTag(8226260u), TaggingUtilities.ReserveTag(8226261u), TaggingUtilities.ReserveTag(8226262u)))
		{
			try
			{
				suiteData = GenerateLocalSuiteData(cultureName);
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(8226263u, ULSCat.msoulscat_SPS_UserProfiles, ex);
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8226264u), ex);
				throw;
			}
			sPReliabilityMonitor.Success();
		}
		if (suiteData != null)
		{
			suiteData.DoNotCache = doNotCache;
		}
		return suiteData;
	}

	private static void GetSuiteSettingFromContext(out string locale, out int suiteversion, out bool isMobile)
	{
		HttpContext current = HttpContext.Current;
		string text = null;
		locale = null;
		suiteversion = 2;
		isMobile = false;
		if (current != null && current.Request != null)
		{
			text = SPRequestParameterUtility.TryGetValue<string>(current.Request, "Locale");
			suiteversion = SPRequestParameterUtility.TryGetValue<int>(current.Request, "v");
			isMobile = SPRequestParameterUtility.TryGetValue<bool>(current.Request, "isMobile");
		}
		if (!string.IsNullOrEmpty(text))
		{
			try
			{
				CultureInfo.GetCultureInfo(text);
				locale = text;
			}
			catch (ArgumentException)
			{
			}
		}
		if (string.IsNullOrEmpty(text))
		{
			text = "en-US";
		}
		if (suiteversion < 2)
		{
			suiteversion = 2;
		}
	}

	private static bool TryGetSuiteDataVersionFromContext(out int suiteDataVersion)
	{
		HttpContext current = HttpContext.Current;
		string s = SPRequestParameterUtility.TryGetValue<string>(current.Request, "v");
		return int.TryParse(s, out suiteDataVersion);
	}

	[ClientCallableMethod(RequiredRight = ResourceRight.None, ClientLibraryTargets = ClientLibraryTargets.RESTful, Name = "GetSuiteNavData", OperationType = OperationType.Read)]
	public static string GetSuiteNavData()
	{
		if (ServerApplication.IsSPO)
		{
			return string.Empty;
		}
		uint startTag = TaggingUtilities.ReserveTag(17077393u);
		uint successTag = TaggingUtilities.ReserveTag(17077394u);
		uint num = TaggingUtilities.ReserveTag(17077395u);
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("GetSuiteNavData", startTag, successTag, num);
		try
		{
			bool flag = false;
			GetSuiteSettingFromContext(out var locale, out var suiteversion, out var isMobile);
			SuiteData suiteData = GenerateSuiteNavDataForLocalMySite(locale, flag);
			if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.HybridAppLauncher))
			{
				string spoNavBarDataOut = string.Empty;
				GetHybridRemoteHostURLs(out var remoteDocumentsHostUrl, out var remoteSitesHostUrl);
				if (!string.IsNullOrEmpty(remoteDocumentsHostUrl) && !string.IsNullOrEmpty(remoteSitesHostUrl) && SPContext.Current != null)
				{
					UserProfileApplicationProxy proxy = UserProfileApplicationProxy.GetProxy(SPServiceContext.Current);
					bool flag2 = proxy != null && !proxy.UserProfileApplication.RemotePersonalSitePages.HasFlag(UserProfileApplication.PersonalSitePagesRemoteStatus.DisableHybridAppLauncher);
					ULS.SendTraceTag(17151314u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfile.GetNavBarData hybridAppLauncherEnabled '{0}'", flag2);
					if (flag2)
					{
						flag = true;
						if (TryGetSpoNavBarData(out spoNavBarDataOut, remoteDocumentsHostUrl, locale, suiteversion, isMobile) && !string.IsNullOrEmpty(spoNavBarDataOut) && !spoNavBarDataOut.Equals("{}", StringComparison.OrdinalIgnoreCase) && ShellServiceHybridUtil.TryMergeHybridInternalSuiteNavData(out var result, spoNavBarDataOut, suiteData.NavBarData.WorkloadLinks, suiteversion))
						{
							ULS.SendTraceTag(17151315u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfile.GetNavBarData hybridAppLauncherEnabled and gets applauncher data successfully");
							sPReliabilityMonitor.Success();
							return result;
						}
						ULS.SendTraceTag(17151316u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfile.GetNavBarData hybridAppLauncherEnabled but can not get the applauncher data");
					}
				}
			}
			suiteData.DoNotCache = flag;
			string result2 = SerializeSuiteData(suiteData);
			if (flag)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(17077396u), "fail to get the spo data");
			}
			else
			{
				sPReliabilityMonitor.Success();
			}
			return result2;
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(num, ex);
			ULS.SendExceptionTag(17077397u, ULSCat.msoulscat_SPS_UserProfiles, ex);
			return string.Empty;
		}
	}

	private static bool TryGetSpoNavBarData(out string spoNavBarDataOut, string spoUrl, string cultureName, int suiteVersion = 2, bool isMobile = false)
	{
		bool flag = false;
		string text = null;
		spoNavBarDataOut = null;
		for (int i = 0; i < 2; i = checked(i + 1))
		{
			if (flag)
			{
				break;
			}
			try
			{
				text = GetSpoNavBarDataCore(spoUrl, cultureName, suiteVersion, isMobile);
				flag = true;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(9258785u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfile.GetNavBarData silently ignored exception '{0}', url {1}", ex, spoUrl);
			}
		}
		if (!flag)
		{
			return false;
		}
		spoNavBarDataOut = text;
		return true;
	}

	private static string GetSpoNavBarDataCore(string spoUrl, string cultureName, int suiteVersion, bool isMobile)
	{
		string xml = null;
		string uriString = string.Format(CultureInfo.InvariantCulture, "{0}_api/AppLauncher/GetData(suiteVersion={1},isMobileRequest={2},locale='{3}',onPremVer='{4}')", spoUrl, suiteVersion, isMobile ? "true" : "false", SPHttpUtility.UrlKeyValueEncode(cultureName ?? "en-us"), OnPremVer);
		HttpWebRequest httpWebRequest = (HttpWebRequest)WebRequest.Create(new Uri(uriString));
		httpWebRequest.Method = "GET";
		httpWebRequest.Credentials = SPOAuth2BearerCredentials.Create(null, null);
		httpWebRequest.PreAuthenticate = true;
		httpWebRequest.Timeout = 180000;
		httpWebRequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer");
		httpWebRequest.ContentType = "application/json";
		httpWebRequest.ContentLength = 0L;
		using (HttpWebResponse httpWebResponse = httpWebRequest.GetResponse() as HttpWebResponse)
		{
			StreamReader streamReader = new StreamReader(httpWebResponse.GetResponseStream());
			xml = streamReader.ReadToEnd();
		}
		return GetSuiteNavDataFromXMLString(xml);
	}

	private static string GetSuiteNavDataFromXMLString(string xml)
	{
		if (string.IsNullOrWhiteSpace(xml))
		{
			return string.Empty;
		}
		XmlDocument xmlDocument = new XmlDocument();
		xmlDocument.InnerXml = xml;
		XmlElement documentElement = xmlDocument.DocumentElement;
		if (string.IsNullOrEmpty(documentElement.InnerText))
		{
			return string.Empty;
		}
		return documentElement.InnerText.Trim();
	}
}
