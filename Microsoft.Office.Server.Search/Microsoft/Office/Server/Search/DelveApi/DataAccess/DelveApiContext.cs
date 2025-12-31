using System;
using System.Globalization;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck;
using Microsoft.Office.Server.Search.DelveApi.REST;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration.Claims;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess;

internal sealed class DelveApiContext : Microsoft.Office.Server.Search.DelveApi.DataAccess.DelveApiContextBase
{
	private const string DelveMiddleTierBasePath = "/_vti_bin/DelveApi.ashx";

	private readonly SPContext spContext;

	private Uri sharePointUrl;

	private Uri owaRootUrl;

	private Uri apiRootUrl;

	private Uri azureActiveDirectoryServerUrl;

	public SPContext SPContext { get; private set; }

	public override Uri ApiRootUrl
	{
		get
		{
			if (apiRootUrl == null)
			{
				Uri sharePointServerUrl = SharePointServerUrl;
				apiRootUrl = new Uri(string.Format(CultureInfo.InvariantCulture, "{0}://{1}{2}", new object[3] { sharePointServerUrl.Scheme, sharePointServerUrl.Authority, "/_vti_bin/DelveApi.ashx" }));
			}
			return apiRootUrl;
		}
	}

	public override Uri SharePointServerUrl
	{
		get
		{
			if (base.EdogFwdOverride)
			{
				return new Uri("https://msft-my.spoppe.com/");
			}
			return sharePointUrl ?? (sharePointUrl = ExtractApiRootUrlFromHttpRequest());
		}
		protected set
		{
			throw new NotImplementedException("Setting SharePointServerUrl is not implemented");
		}
	}

	public override Uri ExchangeServerUrl
	{
		get
		{
			if (base.EdogFwdOverride)
			{
				return new Uri("https://outlook.office365.com/");
			}
			if (null == owaRootUrl)
			{
				owaRootUrl = ExtractOwaRootUrlFromHeaders() ?? GetExchangeMailHostUrl();
			}
			return owaRootUrl;
		}
	}

	public override Uri AzureActiveDirectoryServerUrl
	{
		get
		{
			if (base.EdogFwdOverride)
			{
				return new Uri("https://graph.windows.net/microsoft.com/");
			}
			if (azureActiveDirectoryServerUrl == null)
			{
				Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.SharePointOmUtilities sharePointOmUtilities = new Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.SharePointOmUtilities();
				azureActiveDirectoryServerUrl = new Uri(string.Format(CultureInfo.InvariantCulture, "https://{0}/", new object[1] { sharePointOmUtilities.GetAadGraphEndpoint() }));
			}
			return azureActiveDirectoryServerUrl;
		}
	}

	public override string UserDisplayName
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

	public override string UserName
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
					ULS.SendTraceTag(7907229u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Unable to get user name using login name, exception: {0}", ex);
				}
			}
			return null;
		}
	}

	public DelveApiContext(HttpContext httpContext, SPContext spContext)
		: base(httpContext)
	{
		if (spContext == null)
		{
			throw new ArgumentNullException("SharePoint Context is null");
		}
		SPContext = (this.spContext = spContext);
	}

	private Uri ExtractOwaRootUrlFromHeaders()
	{
		string text = null;
		if (base.RequestHttpHeaders != null)
		{
			text = base.RequestHttpHeaders["X-Delve-OwaRootUri"];
		}
		if (!string.IsNullOrEmpty(text))
		{
			try
			{
				return new Uri(text, UriKind.Absolute);
			}
			catch (UriFormatException)
			{
				string message = string.Format(CultureInfo.InvariantCulture, "The string '{0}' specified in the {1} header is not a valid URI.", new object[2] { text, "X-Delve-OwaRootUri" });
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidOwaUrl, message);
			}
		}
		return null;
	}

	private Uri ExtractApiRootUrlFromHttpRequest()
	{
		string text2;
		try
		{
			HttpRequest request = base.RequestContext.Request;
			string text = request.ServerVariables["HTTP_HOST"];
			string scheme = request.Url.Scheme;
			string serverRelativeUrl = spContext.Site.ServerRelativeUrl;
			text2 = string.Format(CultureInfo.InvariantCulture, "{0}://{1}{2}", new object[3] { scheme, text, serverRelativeUrl });
			ULS.SendTraceTag(8714380u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Detected SharePoint root URL: {0}", text2);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8714381u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Detection of SharePoint URL failed: {0}", ex);
			return null;
		}
		return new Uri(text2);
	}
}
