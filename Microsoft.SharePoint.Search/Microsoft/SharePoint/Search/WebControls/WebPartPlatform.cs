using System;
using System.Globalization;
using System.Security;
using System.Web;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Search.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Search.WebControls;

internal class WebPartPlatform : ISearchWebPartPlatform
{
	private static ISearchWebPartPlatform s_platform;

	internal static ISearchWebPartPlatform Current
	{
		get
		{
			if (s_platform == null)
			{
				s_platform = new WebPartPlatform();
			}
			return s_platform;
		}
	}

	public string ApplicationName
	{
		get
		{
			if (HttpContext.Current == null)
			{
				return null;
			}
			SPSite sPSite = null;
			sPSite = SPControl.GetContextSite(HttpContext.Current);
			if (sPSite == null)
			{
				return null;
			}
			SPServiceInstance searchServiceInstance = sPSite.SearchServiceInstance;
			SPSearchServiceInstance sPSearchServiceInstance = null;
			if (searchServiceInstance != null)
			{
				sPSearchServiceInstance = searchServiceInstance as SPSearchServiceInstance;
			}
			if (sPSearchServiceInstance == null)
			{
				throw new SrhdcException(GetLocResourceString(LocStringId.NoIndexerAssignedToContentDatabase), 0);
			}
			return sPSearchServiceInstance.ApplicationName;
		}
	}

	public string SiteUrl
	{
		get
		{
			string empty = string.Empty;
			HttpContext current = HttpContext.Current;
			if (current == null)
			{
				return empty;
			}
			SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
			if (contextWeb == null)
			{
				return empty;
			}
			empty = contextWeb.Url;
			if (string.IsNullOrEmpty(empty))
			{
				return string.Empty;
			}
			if (empty.EndsWith("/"))
			{
				return empty;
			}
			return empty + "/";
		}
	}

	public bool NeedCAS => false;

	public bool HasCustomSecurity => false;

	public NamedPermissionSet FullTrustPermissionSet => null;

	public string SharedImagePathRelativeToSite => SPHttpUtility.UrlPathEncode("_layouts/images/", allowHashParameter: false);

	public CultureInfo SiteCulture => CultureInfo.CurrentCulture;

	private WebPartPlatform()
	{
	}

	public IQueryUIError CreateQueryUIErrorObject()
	{
		return new QueryUIError();
	}

	public IUrlBuilder CreateUrlBuilder(string str)
	{
		return new WSSUrlBuilder(str);
	}

	public string HtmlEncode(string str)
	{
		return SPHttpUtility.HtmlEncode(str);
	}

	public string HtmlAttributeEncode(string str)
	{
		return SPHttpUtility.HtmlEncode(str);
	}

	public string HtmlUrlAttributeEncode(string str)
	{
		return SPHttpUtility.HtmlUrlAttributeEncode(str);
	}

	public string UrlPathEncode(string str)
	{
		return SPHttpUtility.UrlPathEncode(str, allowHashParameter: false);
	}

	public string UrlKeyValueEncode(string str)
	{
		return SPHttpUtility.UrlKeyValueEncode(str);
	}

	public void DemandPermission()
	{
	}

	public bool CustomSecurityCheck()
	{
		return true;
	}

	public IDisposable BeginSecurityContext()
	{
		return null;
	}

	public string GetLocResourceString(LocStringId lsid)
	{
		return StringResourceManager.GetString(lsid);
	}

	public string GetResourceFileUrl(string str)
	{
		return string.Empty;
	}

	public string GetStringByStringId(string str)
	{
		return StringResourceManager.GetStringByStringId(str);
	}
}
