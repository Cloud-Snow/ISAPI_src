using System;
using System.Globalization;
using System.Security;
using System.Web;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.WebControls;

internal class WebPartPlatform : Microsoft.Office.Server.Search.WebControls.ISearchWebPartPlatform
{
	private static Microsoft.Office.Server.Search.WebControls.ISearchWebPartPlatform s_platform;

	internal static Microsoft.Office.Server.Search.WebControls.ISearchWebPartPlatform Current
	{
		get
		{
			if (s_platform == null)
			{
				s_platform = new Microsoft.Office.Server.Search.WebControls.WebPartPlatform();
			}
			return s_platform;
		}
	}

	public string ApplicationName => SearchContext.Current.SearchApplication.ApplicationName;

	public string SiteUrl
	{
		get
		{
			string text = null;
			SPWeb sPWeb = null;
			if (SPContext.Current != null)
			{
				sPWeb = SPContext.Current.Web;
			}
			if (sPWeb != null)
			{
				text = sPWeb.Url;
			}
			if (string.IsNullOrEmpty(text))
			{
				return string.Empty;
			}
			if (text.EndsWith("/"))
			{
				return text;
			}
			return text + "/";
		}
	}

	public bool NeedCAS => false;

	public bool HasCustomSecurity => false;

	public NamedPermissionSet FullTrustPermissionSet => null;

	public string SharedImagePathRelativeToSite => "_layouts/images/";

	public CultureInfo SiteCulture => SPContext.Current.Web.Locale;

	private WebPartPlatform()
	{
	}

	public Microsoft.Office.Server.Search.WebControls.IQueryUIError CreateQueryUIErrorObject()
	{
		return new Microsoft.Office.Server.Search.WebControls.QueryUIError();
	}

	public Microsoft.Office.Server.Search.WebControls.IUrlBuilder CreateUrlBuilder(string str)
	{
		return new Microsoft.Office.Server.Search.WebControls.UrlBuilder(str);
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
		return HttpEncodingUtility.UrlPathEncode(str);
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

	public string GetLocResourceString(Microsoft.Office.Server.Search.LocStringId lsid)
	{
		return Microsoft.Office.Server.Search.StringResourceManager.GetString(lsid);
	}

	public string GetResourceFileUrl(string str)
	{
		string serverRelativeUrl = SPControl.GetContextWeb(HttpContext.Current).ServerRelativeUrl;
		return serverRelativeUrl + "_layouts/images/" + str;
	}

	public string GetStringByStringId(string str)
	{
		return Microsoft.Office.Server.Search.StringResourceManager.GetStringByStringId(str);
	}
}
