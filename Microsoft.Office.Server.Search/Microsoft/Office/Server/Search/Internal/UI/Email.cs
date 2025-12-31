using System;
using System.Security.Permissions;
using System.Threading.Tasks;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.EmailDigest;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class Email : IHttpHandler
{
	private string url;

	private string requestId;

	private string docId;

	private string sourceType;

	private string linkType;

	public bool IsReusable => true;

	public void ProcessRequest(HttpContext context)
	{
		HttpRequest request = context.Request;
		url = HttpUtility.UrlDecode(SPRequestParameterUtility.TryGetValue<string>(request, "url", SPRequestParameterSource.QueryStringValues));
		requestId = SPRequestParameterUtility.TryGetValue<string>(request, "id", SPRequestParameterSource.QueryStringValues);
		docId = SPRequestParameterUtility.TryGetValue<string>(request, "docid", SPRequestParameterSource.QueryStringValues);
		sourceType = SPRequestParameterUtility.TryGetValue<string>(request, "sourceType", SPRequestParameterSource.QueryStringValues);
		linkType = SPRequestParameterUtility.TryGetValue<string>(request, "linktype", SPRequestParameterSource.QueryStringValues);
		switch (sourceType)
		{
		case "EmailDigest":
			ProcessEmailDigestRequest(context);
			break;
		case "ViralNotification":
			ProcessViralNotificationRequest();
			break;
		case "DelveEmbed":
			ProcessDelveEmbedRequest();
			break;
		default:
			ProcessRequestDefault();
			break;
		}
	}

	private void ProcessViralNotificationRequest()
	{
		if (!string.IsNullOrEmpty(url))
		{
			ULS.SendTraceTag(7702626u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Redirection of request '{0}' successful", requestId);
			SPUtility.Redirect(url, SPRedirectFlags.Default, HttpContext.Current);
		}
		ULS.SendTraceTag(7702627u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Redirection of request '{0}' failed", requestId);
	}

	private void ProcessEmailDigestRequest(HttpContext context)
	{
		ULS.SendTraceTag(6107276u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Redirect Request Id: '{0}'", requestId);
		if (!string.IsNullOrEmpty(url))
		{
			if (!string.IsNullOrEmpty(docId))
			{
				SendShownAndClickedSignals(context, url, requestId, docId);
			}
			SPUtility.Redirect(url, SPRedirectFlags.Default, HttpContext.Current);
		}
		ULS.SendTraceTag(6107278u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Redirection of request '{0}' failed", requestId);
	}

	private void ProcessDelveEmbedRequest()
	{
		if (!string.IsNullOrEmpty(url) && !string.IsNullOrEmpty(linkType))
		{
			ULS.SendTraceTag(8451231u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Redirection of request '{0}' with link type '{1}' is successful", requestId, linkType);
			Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.WriteSlapiLog(new DelveEmbedClickLog(Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.GetGuidFromStringId(requestId), url, linkType, pRedirected: true));
			SPUtility.Redirect(url, SPRedirectFlags.Default, HttpContext.Current);
		}
		ULS.SendTraceTag(8451232u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Redirection of request '{0}' with link type '{1}' failed", requestId, linkType);
		Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.WriteSlapiLog(new DelveEmbedClickLog(Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.GetGuidFromStringId(requestId), url, linkType, pRedirected: false));
	}

	private void ProcessRequestDefault()
	{
		if (!string.IsNullOrEmpty(url))
		{
			ULS.SendTraceTag(8451233u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Redirection of request '{0}' is successful", requestId);
			SPUtility.Redirect(url, SPRedirectFlags.Default, HttpContext.Current);
		}
		ULS.SendTraceTag(8451234u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Redirection of request '{0}' failed", requestId);
	}

	private static void SendShownAndClickedSignals(HttpContext context, string url, string requestId, string docId)
	{
		try
		{
			UserProfile userProfile = ProfileLoader.GetProfileLoader(SPServiceContext.Current).GetUserProfile();
			Microsoft.Office.Server.Search.EmailDigest.EmailDigestDelveApiConnector emailDigestDelveApiConnector = new Microsoft.Office.Server.Search.EmailDigest.EmailDigestDelveApiConnector(context, userProfile, url, requestId, docId);
			Task<bool> task = emailDigestDelveApiConnector.ExecuteSendShownSignalPostAsync();
			task.Wait();
			ULS.SendTraceTag(7436131u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Shown signal call was successful: '{0}'", task.IsCompleted && task.Result);
			Task<bool> task2 = emailDigestDelveApiConnector.ExecuteSendClickedSignalPostAsync();
			task2.Wait();
			ULS.SendTraceTag(7436160u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Clicked signal call was successful: '{0}'", task2.IsCompleted && task2.Result);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7436161u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "We failed to send Signals: {0}", ex);
			throw;
		}
	}
}
