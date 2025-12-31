using System;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Web;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal class SPS2SAppUtility
{
	[Flags]
	public enum DebugPropertySource
	{
		Header = 1,
		Cookie = 2,
		All = 3
	}

	private enum ProfileSource
	{
		Cached,
		nonCached
	}

	internal static bool TryOpenWeb(Uri url, out SPSite site, out SPWeb web, out bool inSPContext)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		string name = "SPS2SAppUtility.TryOpenWeb(" + url.ToString() + ")";
		using (new SPMonitoredScope(name))
		{
			site = null;
			web = null;
			if (IsContextWeb(url) || IsContextWeb(new Uri(url.GetComponents(UriComponents.SchemeAndServer | UriComponents.Path, UriFormat.UriEscaped))))
			{
				site = SPContext.Current.Site;
				web = SPContext.Current.Web;
				inSPContext = true;
				return web.Exists;
			}
			inSPContext = false;
			using (new MBUtilities.SPSecCatchAccessDeniedException())
			{
				try
				{
					site = new SPSite(url.ToString());
					web = site.OpenWeb(url.LocalPath, requireExactUrl: false);
					return web.Exists;
				}
				catch (Exception ex)
				{
					bool flag = IsExceptionForLocalResource(url, ex);
					if (!flag)
					{
						if (site != null)
						{
							site.Close();
						}
						if (web != null)
						{
							web.Close();
						}
					}
					return flag;
				}
			}
		}
	}

	internal static bool IsExceptionForLocalResource(Uri url, Exception ex)
	{
		if (ex is UnauthorizedAccessException)
		{
			ULS.SendTraceTag(2450504u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPS2SAppUtility.TryOpenWeb UnauthorizedAccessException caught: {0}", ex.ToString());
			return true;
		}
		if (ex is DirectoryNotFoundException)
		{
			ULS.SendTraceTag(2450505u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPS2SAppUtility.TryOpenWeb DirectoryNotFoundException caught: {0}", ex.ToString());
			return true;
		}
		if (ex is FileNotFoundException)
		{
			ULS.SendTraceTag(2450506u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPS2SAppUtility.TryOpenWeb FileNotFoundException caught: {0}", ex.ToString());
			if (url != null && SPAlternateUrl.ContextUri != null)
			{
				Uri uri = SPFarm.Local.AlternateUrlCollections.RebaseUriWithAlternateUri(SPAlternateUrl.ContextUri, SPUrlZone.Default);
				Uri uri2 = SPFarm.Local.AlternateUrlCollections.RebaseUriWithAlternateUri(url, SPUrlZone.Default);
				return Uri.Compare(uri, uri2, UriComponents.HostAndPort, UriFormat.SafeUnescaped, StringComparison.OrdinalIgnoreCase) == 0;
			}
			return false;
		}
		if (ex is SqlException)
		{
			ULS.SendTraceTag(2450507u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPS2SAppUtility.TryOpenWeb SqlException caught: {0}", ex.ToString());
			return false;
		}
		ULS.SendTraceTag(2450508u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPS2SAppUtility.IsTargetLocal Exception caught: {0}", ex.ToString());
		return false;
	}

	internal static bool IsContextWeb(Uri url)
	{
		if (SPContext.Current != null)
		{
			return IsUrlOfWeb(url, SPContext.Current.Web);
		}
		return false;
	}

	internal static bool IsUrlOfWeb(Uri uri, SPWeb web)
	{
		if (web != null)
		{
			return Uri.Compare(new Uri(UrlUtility.EnsureTrailingSlash(uri.AbsoluteUri)), new Uri(UrlUtility.EnsureTrailingSlash(web.Url)), UriComponents.AbsoluteUri, UriFormat.UriEscaped, StringComparison.OrdinalIgnoreCase) == 0;
		}
		return false;
	}

	public static string GetRequestProperty(string name, DebugPropertySource source = DebugPropertySource.All)
	{
		if (HttpContext.Current != null && HttpContext.Current.Request != null)
		{
			if ((source & DebugPropertySource.Header) == DebugPropertySource.Header)
			{
				string text = HttpContext.Current.Request.Headers[name];
				if (!string.IsNullOrEmpty(text))
				{
					return text;
				}
			}
			if ((source & DebugPropertySource.Cookie) == DebugPropertySource.Cookie)
			{
				HttpCookieCollection cookies = HttpContext.Current.Request.Cookies;
				return cookies[name]?.Value;
			}
		}
		return null;
	}

	internal static Uri GetPersonalUrl(ref UserProfile profile)
	{
		string name = "SPS2SAppUtility.GetPersonalUrl()";
		checked
		{
			using (new SPMonitoredScope(name))
			{
				string text = string.Empty;
				string accountName = profile.AccountName;
				if (!profile.IsSelf)
				{
					text = profile.MakePersonalSiteUrl();
					if (string.IsNullOrEmpty(text))
					{
						throw new Microsoft.Office.Server.UserProfiles.SocialDataStoreException(SocialDataStoreExceptionCode.PersonalSiteNotFound, SPUtility.GetLocalizedString("$Resources:osrvcore,SocialDataStoreException_PersonalSiteNotFound", null, (uint)CultureInfo.CurrentUICulture.LCID));
					}
				}
				else
				{
					string[] names = Enum.GetNames(typeof(ProfileSource));
					foreach (string text2 in names)
					{
						if (text2 == "nonCached")
						{
							SPServiceContext current = SPServiceContext.Current;
							if (current == null)
							{
								throw new FollowedContentException(FollowedContentExceptionCode.ItemDoesNotExist, SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_ItemDoesNotExist", null, (uint)CultureInfo.CurrentUICulture.LCID));
							}
							UserProfileManager userProfileManager = ProfileLoader.GetProfileLoader(current).GetUserProfileManager();
							if (userProfileManager == null)
							{
								throw new FollowedContentException(FollowedContentExceptionCode.ItemDoesNotExist, SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_ItemDoesNotExist", null, (uint)CultureInfo.CurrentUICulture.LCID));
							}
							UserProfile userProfile = userProfileManager.GetUserProfile(accountName, doNotResolveToMasterAccount: false, loadFullProfile: true);
							if (userProfile == null)
							{
								throw new FollowedContentException(FollowedContentExceptionCode.ItemDoesNotExist, SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_ItemDoesNotExist", null, (uint)CultureInfo.CurrentUICulture.LCID));
							}
							profile = userProfile;
						}
						text = profile.MakePersonalSiteUrl();
						if (!string.IsNullOrEmpty(text))
						{
							break;
						}
					}
				}
				if (string.IsNullOrEmpty(text))
				{
					UserProfileManager profileManager = profile.ProfileManager;
					if (!profileManager.UserProfileApplicationProxy.CheckUserAccess(profileManager.PartitionID, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UseMicrobloggingAndFollowing))
					{
						throw new Microsoft.Office.Server.UserProfiles.SocialDataStoreException(SocialDataStoreExceptionCode.CannotCreatePersonalSite, SPUtility.GetLocalizedString("$Resources:osrvcore,SocialDataStoreException_CannotCreatePersonalSite", null, (uint)CultureInfo.CurrentUICulture.LCID));
					}
					throw new Microsoft.Office.Server.UserProfiles.SocialDataStoreException(SocialDataStoreExceptionCode.PersonalSiteNotFound, SPUtility.GetLocalizedString("$Resources:osrvcore,SocialDataStoreException_PersonalSiteNotFound", null, (uint)CultureInfo.CurrentUICulture.LCID));
				}
				return new Uri(text);
			}
		}
	}

	public static Uri GetServerUrl(Uri url)
	{
		return new Uri(url.Scheme + "://" + url.GetComponents(UriComponents.HostAndPort, UriFormat.UriEscaped));
	}
}
