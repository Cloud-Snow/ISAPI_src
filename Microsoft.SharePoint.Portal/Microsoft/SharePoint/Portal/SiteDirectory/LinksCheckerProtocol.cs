using System;
using System.IO;
using System.Net;
using System.Text;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Security;
using Microsoft.SharePoint.Portal.WebControls;

namespace Microsoft.SharePoint.Portal.SiteDirectory;

internal static class LinksCheckerProtocol
{
	private const int HttpRequestTimeout = 100000;

	internal static LinkStatus CheckAndUpdateLinkStatus(SPListItem site)
	{
		return CheckAndUpdateLinkStatus(site, isMetaDataSyncEnabled: false);
	}

	internal static LinkStatus CheckAndUpdateLinkStatus(SPListItem site, bool isMetaDataSyncEnabled)
	{
		string protocolError = null;
		string connectionError = null;
		string siteName = null;
		string siteDescription = null;
		LinkStatus linkStatus = LinkStatus.OK;
		bool flag = false;
		string text = string.Empty;
		SPModerationStatusType status = SPModerationStatusType.Approved;
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (site.ModerationInformation != null)
		{
			status = site.ModerationInformation.Status;
		}
		object obj = site["URL"];
		if (obj == null)
		{
			linkStatus = LinkStatus.Broken;
		}
		else
		{
			text = new SPFieldUrlValue(obj.ToString()).Url;
			if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(text.Trim()))
			{
				linkStatus = LinkStatus.Broken;
			}
		}
		ULS.SendTraceTag(947205990u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Verbose, "Pinging URL: {0}", text);
		if (linkStatus == LinkStatus.OK)
		{
			if (isMetaDataSyncEnabled)
			{
				linkStatus = GetSiteMetaData(text, out siteName, out siteDescription);
				if (linkStatus == LinkStatus.OK)
				{
					if (siteName != null)
					{
						site["Title"] = siteName;
						flag = true;
					}
					if (siteDescription != null)
					{
						site["Description"] = siteDescription;
						flag = true;
					}
				}
				else
				{
					linkStatus = CheckLink(text, out connectionError, out protocolError);
				}
			}
			else
			{
				linkStatus = CheckLink(text, out connectionError, out protocolError);
			}
		}
		switch (linkStatus)
		{
		case LinkStatus.Broken:
			ULS.SendTraceTag(947205991u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Verbose, "Link Broken {0}", text + ":" + connectionError + " (" + protocolError + ")");
			site["URLStatus"] = StringResourceManager.GetString(LocStringId.LinksCheckerStatus_Broken);
			flag = true;
			break;
		case LinkStatus.OK:
			ULS.SendTraceTag(947205992u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Verbose, "Link OK {0}", text + ":" + connectionError + " (" + protocolError + ")");
			site["URLStatus"] = StringResourceManager.GetString(LocStringId.LinksCheckerStatus_OK);
			flag = true;
			break;
		default:
			ULS.SendTraceTag(947205993u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Verbose, "Link Unknown {0}", text + ":" + connectionError + " (" + protocolError + ")");
			site["URLStatus"] = StringResourceManager.GetString(LocStringId.LinksCheckerStatus_Indeterminate);
			flag = true;
			break;
		}
		if (flag)
		{
			if (site.ModerationInformation != null)
			{
				site.ModerationInformation.Status = status;
			}
			site.Update();
		}
		return linkStatus;
	}

	private static LinkStatus CheckLink(string url, out string connectionError, out string protocolError)
	{
		LinkStatus result = LinkStatus.OK;
		WebExceptionStatus webExceptionStatus = WebExceptionStatus.Success;
		HttpStatusCode httpStatusCode = HttpStatusCode.OK;
		Exception ex = null;
		try
		{
			using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
			{
				HttpWebRequest httpWebRequest = (HttpWebRequest)WebRequest.Create(url);
				httpWebRequest.Timeout = 100000;
				httpWebRequest.ReadWriteTimeout = 100000;
				httpWebRequest.MaximumAutomaticRedirections = 1;
				httpWebRequest.Credentials = CredentialCache.DefaultCredentials;
				HttpWebResponse httpWebResponse = null;
				if (httpWebRequest.Proxy != null)
				{
					ULS.SendTraceTag(947205994u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Verbose, "Link Proxy URI is {0}", httpWebRequest.Proxy.GetProxy(new Uri(url)));
				}
				try
				{
					httpWebResponse = (HttpWebResponse)httpWebRequest.GetResponse();
					Stream responseStream = httpWebResponse.GetResponseStream();
					StreamReader streamReader = new StreamReader(responseStream, Encoding.UTF8);
					char[] array = new char[300];
					int length = streamReader.Read(array, 0, array.Length);
					new string(array, 0, length);
				}
				finally
				{
					if (httpWebResponse != null)
					{
						httpWebResponse.Close();
						httpWebResponse = null;
					}
				}
			}
		}
		catch (WebException ex2)
		{
			webExceptionStatus = ex2.Status;
			if (webExceptionStatus == WebExceptionStatus.ProtocolError)
			{
				httpStatusCode = ((HttpWebResponse)ex2.Response).StatusCode;
			}
		}
		catch (Exception ex3)
		{
			ULS.SendExceptionTag(947205995u, ULSCat.msoulscat_SPS_SiteDirectory, ex3, "An exception occurred in LinksCheckerProtocol CheckLinks");
			ex = ex3;
		}
		if (ex != null)
		{
			result = LinkStatus.Unknown;
			connectionError = "Exception";
			protocolError = "";
		}
		else
		{
			switch (webExceptionStatus)
			{
			case WebExceptionStatus.ProtocolError:
			{
				HttpStatusCode httpStatusCode2 = httpStatusCode;
				if (httpStatusCode2 == HttpStatusCode.NotFound || httpStatusCode2 == HttpStatusCode.Gone || httpStatusCode2 == HttpStatusCode.BadGateway)
				{
					result = LinkStatus.Broken;
				}
				break;
			}
			default:
				result = LinkStatus.Broken;
				break;
			case WebExceptionStatus.Success:
				break;
			}
			connectionError = webExceptionStatus.ToString();
			protocolError = httpStatusCode.ToString();
		}
		return result;
	}

	private static LinkStatus GetSiteMetaData(string url, out string siteName, out string siteDescription)
	{
		XmlNode xmlNode = null;
		siteName = null;
		siteDescription = null;
		LinkStatus result = LinkStatus.Unknown;
		try
		{
			using Webs webs = new Webs();
			webs.Url = StringUtils.ConcatUrls(url, "/_vti_bin/webs.asmx");
			using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
			{
				webs.Timeout = 100000;
				webs.Credentials = CredentialCache.DefaultCredentials;
				xmlNode = webs.GetWeb(".");
			}
			siteName = xmlNode.Attributes["Title"].Value;
			siteDescription = xmlNode.Attributes["Description"].Value;
			result = LinkStatus.OK;
		}
		catch (WebException ex)
		{
			if (ex.Status == WebExceptionStatus.ProtocolError && ex.Response != null)
			{
				if (((HttpWebResponse)ex.Response).StatusCode == HttpStatusCode.Unauthorized)
				{
					result = LinkStatus.OK;
				}
				else
				{
					ULS.SendTraceTag(947352370u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.High, "A WebException type exception occurred in LinksCheckerProtocol GetSiteMetaData: {0}", ex.ToString());
				}
			}
			else
			{
				ULS.SendExceptionTag(947205997u, ULSCat.msoulscat_SPS_SiteDirectory, ex, "A WebException type exception occurred in LinksCheckerProtocol GetSiteMetaData");
			}
		}
		catch (Exception ex2)
		{
			ULS.SendExceptionTag(947205998u, ULSCat.msoulscat_SPS_SiteDirectory, ex2, "An exception occurred in LinksCheckerProtocol GetSiteMetaData");
		}
		return result;
	}
}
