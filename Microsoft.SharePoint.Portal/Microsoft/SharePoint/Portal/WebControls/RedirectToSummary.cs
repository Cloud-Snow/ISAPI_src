using System;
using System.Security.Permissions;
using System.Threading;
using System.Web;
using System.Web.Caching;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[Obsolete("This class is obsolete.")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class RedirectToSummary : Page
{
	private string webUrl = "";

	private string viewCacheKey = "SitesListView";

	private Cache cache = HttpContext.Current.Cache;

	private string m_strRedirectUrl = string.Empty;

	private string strLogMessage = string.Empty;

	public string UrlToredirectTo
	{
		get
		{
			return m_strRedirectUrl;
		}
		set
		{
			m_strRedirectUrl = value;
		}
	}

	public RedirectToSummary()
	{
	}

	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		try
		{
			if (DesignTimeHtmlProviderHelper.IsRenderingDesignTime)
			{
				return;
			}
			SPWeb contextWeb = SPControl.GetContextWeb(Context);
			webUrl = contextWeb.Url;
			SPList sPList = null;
			string text = "";
			if (!SiteInfo.HasPermissions(SPRights.ManageWeb) && cache[viewCacheKey] != null)
			{
				string url = (string)cache[viewCacheKey];
				SPUtility.Redirect(url, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
			}
			if (contextWeb.Lists.Count > 0)
			{
				contextWeb.Lists.IncludeRootFolder = true;
				foreach (SPList list in contextWeb.Lists)
				{
					if (((int)list.BaseTemplate).Equals(300))
					{
						if (list.RootFolder.Url.Equals("Lists/Sites"))
						{
							sPList = list;
							break;
						}
						if (sPList == null)
						{
							sPList = list;
						}
					}
				}
				text = GenerateRedirectUrl(sPList);
				if (string.IsNullOrEmpty(text))
				{
					strLogMessage = "No valid view to redirect to was found in the list : " + sPList.Title + ". Valid views include Summary.aspx or a default view for the list";
					Exception ex = new Exception(strLogMessage);
					ULS.SendExceptionTag(930115962u, ULSCat.msoulscat_SPS_WebParts, ex, strLogMessage);
					throw new SPException(StringResourceManager.GetString(LocStringId.SiteRegistry_Redirector_Error_Text));
				}
				SPUtility.Redirect(text, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
				return;
			}
			strLogMessage = "No list was found in the web : " + contextWeb.Name;
			Exception ex2 = new Exception(strLogMessage);
			ULS.SendExceptionTag(930115961u, ULSCat.msoulscat_SPS_WebParts, ex2, strLogMessage);
			throw new SPException(StringResourceManager.GetString(LocStringId.SiteRegistry_Redirector_Error_Text));
		}
		catch (ThreadAbortException)
		{
			throw;
		}
		catch (Exception ex4)
		{
			strLogMessage = "There was an error trying to redirect to either the Summary.aspx page of the default view for the list. Please check the call stack";
			ULS.SendExceptionTag(930116144u, ULSCat.msoulscat_SPS_WebParts, ex4, strLogMessage);
			throw new SPException(StringResourceManager.GetString(LocStringId.SiteRegistry_Redirector_Error_Text));
		}
	}

	private string GenerateRedirectUrl(SPList lst)
	{
		string text = lst.RootFolder.Url + "/" + m_strRedirectUrl;
		string text2 = "";
		SPViewCollection views = lst.Views;
		foreach (SPView item in views)
		{
			if (item.Url.Equals(text))
			{
				text2 = webUrl + "/" + text;
				text2 = AttachUrlParams(text2);
				cache.Insert(viewCacheKey, text2, null, DateTime.Now.AddMinutes(3.0), TimeSpan.Zero);
				return text2;
			}
		}
		if (!lst.DefaultViewUrl.Equals(null))
		{
			text2 = lst.DefaultViewUrl;
			text2 = AttachUrlParams(text2);
			cache.Insert(viewCacheKey, text2, null, DateTime.Now.AddSeconds(2.0), TimeSpan.Zero);
			return text2;
		}
		strLogMessage = "No valid view to redirect to was found in the list : " + lst.Title + ". Valid views include Summary.aspx or a default view for the list";
		Exception ex = new Exception(strLogMessage);
		ULS.SendExceptionTag(930116145u, ULSCat.msoulscat_SPS_WebParts, ex, strLogMessage);
		throw new SPException(StringResourceManager.GetString(LocStringId.SiteRegistry_Redirector_Error_Text));
	}

	private string AttachUrlParams(string url)
	{
		CURLBuilder cURLBuilder = new CURLBuilder(url);
		cURLBuilder.CopyAllParams();
		url = cURLBuilder.URL;
		return url;
	}
}
