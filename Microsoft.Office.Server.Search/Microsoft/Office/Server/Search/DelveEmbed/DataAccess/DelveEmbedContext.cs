using System;
using System.Globalization;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration.Claims;

namespace Microsoft.Office.Server.Search.DelveEmbed.DataAccess;

internal sealed class DelveEmbedContext
{
	private readonly SPContext spContext;

	private readonly HttpContext delveEmbedRequestContext;

	private string sharePointUrl;

	public SPContext SPContext { get; private set; }

	public HttpContext DelveEmbedRequestContext => delveEmbedRequestContext;

	public Uri SharePointServerUrl
	{
		get
		{
			if (string.IsNullOrEmpty(sharePointUrl))
			{
				try
				{
					HttpRequest request = delveEmbedRequestContext.Request;
					string text = request.ServerVariables["HTTP_HOST"];
					string scheme = request.Url.Scheme;
					string serverRelativeUrl = spContext.Site.ServerRelativeUrl;
					sharePointUrl = string.Format(CultureInfo.InvariantCulture, "{0}://{1}{2}", new object[3] { scheme, text, serverRelativeUrl });
					ULS.SendTraceTag(8409746u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "DelveEmbed:: Detected SharePoint root URL: {0}", sharePointUrl);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(8409747u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "DelveEmbed:: Detection of SharePoint URL failed: {0}", ex);
				}
			}
			return new Uri(sharePointUrl);
		}
	}

	public string UserDisplayName
	{
		get
		{
			if (spContext.Web != null && spContext.Web.CurrentUser != null)
			{
				return spContext.Web.CurrentUser.Name;
			}
			return null;
		}
	}

	public string UserName
	{
		get
		{
			if (spContext.Web != null && spContext.Web.CurrentUser != null)
			{
				if (!string.IsNullOrEmpty(spContext.Web.CurrentUser.Email))
				{
					return spContext.Web.CurrentUser.Email;
				}
				try
				{
					SPClaimProviderManager local = SPClaimProviderManager.Local;
					if (local != null)
					{
						return local.DecodeClaim(spContext.Web.CurrentUser.LoginName).Value;
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(8409748u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "Unable to get user name using login name, exception: {0}", ex);
				}
			}
			return null;
		}
	}

	public DelveEmbedContext(HttpContext httpContext)
	{
		if (SPContext.Current == null)
		{
			throw new ArgumentNullException("SharePoint Context is null");
		}
		spContext = SPContext.Current;
		delveEmbedRequestContext = httpContext;
	}
}
