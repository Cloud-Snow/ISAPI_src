using System;
using System.Globalization;
using System.Security.Permissions;
using System.Threading;
using System.Web;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server;

internal class SiteContext
{
	public const string SharedImagePathRelativeToSite = "_layouts/images/";

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private CultureInfo siteLocale;

	internal CultureInfo SiteUICulture
	{
		get
		{
			if (HttpContext.Current == null)
			{
				return siteLocale;
			}
			return Thread.CurrentThread.CurrentUICulture;
		}
	}

	internal CultureInfo SiteCulture
	{
		get
		{
			if (HttpContext.Current == null)
			{
				return siteLocale;
			}
			return Thread.CurrentThread.CurrentCulture;
		}
	}

	public static Microsoft.Office.Server.SiteContext Current
	{
		get
		{
			Microsoft.Office.Server.SiteContext siteContext = (Microsoft.Office.Server.SiteContext)HttpContext.Current.Items["SiteContext"];
			if (siteContext == null)
			{
				siteContext = new Microsoft.Office.Server.SiteContext(SPServiceContext.GetContext(HttpContext.Current));
			}
			HttpContext.Current.Items["SiteContext"] = siteContext;
			return siteContext;
		}
	}

	internal SiteContext(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Initialize(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext));
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	internal SiteContext(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		Initialize(userProfileApplicationProxy);
	}

	private void Initialize(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy)
	{
		m_UserProfileApplicationProxy = userProfileApplicationProxy;
		siteLocale = new CultureInfo(m_UserProfileApplicationProxy.InstalledDefaultLanguage);
	}

	internal static bool IsMySiteUrl(string currentSiteUrl, string mySitePortalUrl)
	{
		bool result = false;
		if (!string.IsNullOrEmpty(mySitePortalUrl) && !string.IsNullOrEmpty(currentSiteUrl))
		{
			Uri uri = new Uri(UrlUtility.EnsureNoTrailingSlash(mySitePortalUrl.ToUpperInvariant()));
			Uri uri2 = new Uri(UrlUtility.EnsureNoTrailingSlash(currentSiteUrl.ToUpperInvariant()));
			result = UrlUtility.EquivalentUris(uri, uri2);
			if (uri2.GetLeftPart(UriPartial.Authority).Contains("localhost"))
			{
				result = true;
			}
		}
		return result;
	}
}
