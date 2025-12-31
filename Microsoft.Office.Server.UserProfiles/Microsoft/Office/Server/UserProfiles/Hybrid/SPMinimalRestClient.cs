using System;
using System.Globalization;
using System.IO;
using System.Net;
using System.Security.Permissions;
using System.Text;
using System.Xml;
using System.Xml.XPath;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.IdentityModel.OAuth2;

namespace Microsoft.Office.Server.UserProfiles.Hybrid;

internal sealed class SPMinimalRestClient
{
	private const string BearerTokenPrefix = "Bearer";

	private const string HttpRequestMethod = "GET";

	private const int TimeoutMilliseconds = 30000;

	private const string HttpContentType = "text/xml";

	private const string HttpResponseCharacterSet = "utf-8";

	private const string AcceptedHttpResponseType = "application/xml;odata=verbose";

	private const string ForceAuthenticationHeader = "X-RequestForceAuthentication";

	internal Uri Host { get; private set; }

	internal SPMinimalRestClient(Uri baseSiteUri)
	{
		if (null == baseSiteUri)
		{
			throw new ArgumentNullException("baseSiteUri");
		}
		if (!baseSiteUri.IsAbsoluteUri)
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.Exception_Hybrid_InvalidRemoteSiteHostBaseURI), new object[1] { baseSiteUri }));
		}
		if (!string.IsNullOrWhiteSpace(baseSiteUri.Query))
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.Exception_Hybrid_InvalidRemoteSiteHostBaseURI), new object[1] { baseSiteUri }));
		}
		if (null == SPFarm.Local)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.Exception_Hybrid_NoLocalFarmFound));
		}
		if (!SPFarm.Local.CurrentUserIsAdministrator())
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.Exception_Hybrid_CurrentUserIsNotFarmAdministrator));
		}
		SPSecurityTokenServiceManager local = SPSecurityTokenServiceManager.Local;
		if (local.Status != SPObjectStatus.Online)
		{
			throw new InvalidOperationException(StringResourceManager.GetString("NoSecurityTokenServiceManagerObject"));
		}
		if (!local.AllowOAuthOverHttp && !string.Equals(Uri.UriSchemeHttps, baseSiteUri.Scheme, StringComparison.OrdinalIgnoreCase))
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.Exception_Hybrid_OAuthOverHTTPNotAllowed), new object[1] { baseSiteUri }));
		}
		Host = baseSiteUri;
		ULS.SendTraceTag(8446931u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "Initialized client using base remote site host URI {0}", baseSiteUri);
	}

	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	internal string Query(string query)
	{
		if (string.IsNullOrWhiteSpace(query))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Exception_Hybrid_RESTAPIQueryFragmentIsBlank));
		}
		Uri uri = new Uri(query, UriKind.RelativeOrAbsolute);
		if (uri.IsAbsoluteUri)
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.Exception_Hybrid_RESTAPIQueryFragmentIsAbsolute), new object[1] { uri }));
		}
		Uri uri2 = new Uri(Host, uri);
		ULS.SendTraceTag(8446932u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "Querying REST API {0}", uri2);
		SPServiceContext context = SPServiceContext.GetContext(SPServiceApplicationProxyGroup.Default, SPSiteSubscriptionIdentifier.Default);
		HttpWebRequest httpWebRequest = (HttpWebRequest)WebRequest.Create(uri2);
		httpWebRequest.Method = "GET";
		httpWebRequest.Timeout = 30000;
		httpWebRequest.AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate;
		httpWebRequest.PreAuthenticate = true;
		httpWebRequest.ContentType = "text/xml";
		httpWebRequest.Accept = "application/xml;odata=verbose";
		httpWebRequest.Headers.Add("X-RequestForceAuthentication", bool.TrueString);
		httpWebRequest.Headers.Add(HttpRequestHeader.AcceptCharset, "utf-8");
		httpWebRequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer");
		string text = null;
		using (new SPServiceContextScope(context))
		{
			ICredentials credentials = null;
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				credentials = SPOAuth2BearerCredentials.Create();
			});
			httpWebRequest.Credentials = credentials;
			using HttpWebResponse httpWebResponse = (HttpWebResponse)httpWebRequest.GetResponse();
			using StreamReader streamReader = new StreamReader(httpWebResponse.GetResponseStream(), Encoding.UTF8);
			return streamReader.ReadToEnd();
		}
	}

	internal IXPathNavigable QueryXml(string query)
	{
		string text = Query(query);
		if (string.IsNullOrWhiteSpace(text))
		{
			return null;
		}
		XmlDocument xmlDocument = new XmlDocument();
		using StringReader input = new StringReader(text);
		using XmlTextReader xmlTextReader = new XmlTextReader(input);
		xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
		xmlDocument.Load(xmlTextReader);
		return xmlDocument;
	}
}
