using System;
using System.Collections.Specialized;
using System.Globalization;
using System.Net;
using System.Security.Permissions;
using System.Threading;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Utilities;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class SPWebRequest
{
	private const string SharePointMark = "X-SharePoint-Created-By";

	public static WebRequest SafeCreate(Uri requestUri, SPContext context)
	{
		return SafeCreate(requestUri, context, typeof(Exception), "unknown");
	}

	internal static WebRequest SafeCreate(Uri requestUri, SPContext context, Type callingType, string callingInstanceTag)
	{
		VerifyInputArguments(requestUri, context, callingType, callingInstanceTag);
		PreventLoopback(requestUri, context, callingType, callingInstanceTag);
		string text = CreateSharePointMarkValue(requestUri, context, callingType, callingInstanceTag);
		string text2 = CreateAppContextLoggingValue(context);
		WebRequest webRequest = CreateWebRequest(requestUri);
		if (!(webRequest is HttpWebRequest httpWebRequest))
		{
			ULS.SendTraceTag(2367688u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "[Outbound] [SPWebRequest] Non-http request created. Mark='{0}', App='{1}', TypeName='{2}', InstanceTag='{3}', OutboundUrl='{4}'.", text, text2, callingType.FullName, callingInstanceTag, requestUri.AbsoluteUri);
			return webRequest;
		}
		AddMandatoryHttpHeaders(httpWebRequest, text);
		PreventIntranetCalls(requestUri, context, text, text2);
		ULS.SendTraceTag(1340001u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "[Outbound] [SPWebRequest] Http request created. Mark='{0}', App='{1}', TypeName='{2}', InstanceTag='{3}', OutboundUrl='{4}'.", text, text2, callingType.FullName, callingInstanceTag, requestUri.AbsoluteUri);
		return webRequest;
	}

	private static void VerifyInputArguments(Uri requestUri, SPContext context, Type callingType, string callingInstanceTag)
	{
		Verify.ArgumentNotNullTag(2367689u, ULSCat.msoulscat_WSS_General, requestUri, "requestUri");
		Verify.ArgumentNotNullTag(2367690u, ULSCat.msoulscat_WSS_General, callingType, "callingType");
		Verify.ArgumentNotNullTag(2367691u, ULSCat.msoulscat_WSS_General, callingInstanceTag, "callingInstanceTag");
		if (!requestUri.IsAbsoluteUri)
		{
			SPUtility.ThrowSPExceptionWithTraceTag(2367692u, ULSCat.msoulscat_WSS_General, "WebRequestUriNotAbsolute", requestUri.ToString());
		}
		if (context == null)
		{
			context = SPContext.Current;
		}
		string text = null;
		if (context == null)
		{
			text = "context";
		}
		else if (context.HttpRequestContext == null)
		{
			text = "context.HttpRequestContext";
		}
		else if (context.HttpRequestContext.Request == null)
		{
			text = "context.HttpRequestContext.Request";
		}
		else if (context.HttpRequestContext.Request.Headers == null)
		{
			text = "context.HttpRequestContext.Request.Headers";
		}
		if (!string.IsNullOrEmpty(text))
		{
			SPUtility.ThrowSPExceptionWithTraceTag(2367693u, ULSCat.msoulscat_WSS_General, "WebRequestContextNull", text);
		}
	}

	private static void PreventLoopback(Uri requestUri, SPContext context, Type callingType, string callingInstanceTag)
	{
		NameValueCollection headers = context.HttpRequestContext.Request.Headers;
		string text = headers.Get("X-SharePoint-Created-By");
		if (!string.IsNullOrEmpty(text))
		{
			ULS.SendTraceTag(2367694u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "[SPWebRequest] Denying an outbound request to prevent a loopback! Mark='{0}', TypeName='{1}', InstanceTag='{2}', OutboundUrl='{3}'", text, callingType.FullName, callingInstanceTag, requestUri.AbsoluteUri);
			throw new SPException(SPResource.GetString("WebRequestDeniedLoopback"));
		}
	}

	private static string CreateSharePointMarkValue(Uri requestUri, SPContext context, Type callingType, string callingInstanceTag)
	{
		SPMonitoredScope current = SPMonitoredScope.Current;
		string text = ((current != null) ? ("C" + current.Id.ToString()) : ("T" + Thread.CurrentThread.ManagedThreadId.ToString(CultureInfo.InvariantCulture)));
		SPSiteSubscription siteSubscription = context.SiteSubscription;
		if (siteSubscription != null)
		{
			SPSiteSubscriptionIdentifier id = siteSubscription.Id;
			if (id != null)
			{
				text = text + "/S" + id.Id.ToString();
			}
		}
		ULS.SendTraceTag(2367695u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "[SPWebRequest] Outbound request will be marked as SharePoint-created. Mark='{0}', TypeName='{1}', InstanceTag='{2}', OutboundUrl='{3}'", text, callingType.FullName, callingInstanceTag, requestUri.AbsoluteUri);
		return text;
	}

	private static string CreateAppContextLoggingValue(SPContext context)
	{
		SPWeb web = context.Web;
		if (web != null && web.IsAppWeb)
		{
			SPAppInstance appInstanceForAppWeb = SPAppCatalog.GetAppInstanceForAppWeb(web);
			Guid id = appInstanceForAppWeb.Id;
			Guid productId = appInstanceForAppWeb.App.ProductId;
			return string.Format(CultureInfo.InvariantCulture, "I{0}/P{1}", new object[2] { id, productId });
		}
		return "None";
	}

	private static WebRequest CreateWebRequest(Uri requestUri)
	{
		try
		{
			return WebRequest.Create(requestUri);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1339999u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "[SPWebRequest] An exception has occurred while trying to create a WebRequest based on the input requestUri '{0}'. The exception is {1}.", requestUri.ToString(), ex.ToString());
			throw;
		}
	}

	private static void AddMandatoryHttpHeaders(HttpWebRequest httpWebRequest, string sharePointMarkValue)
	{
		httpWebRequest.Headers.Add("X-SharePoint-Created-By", sharePointMarkValue);
		httpWebRequest.AutomaticDecompression = DecompressionMethods.None;
		httpWebRequest.AllowAutoRedirect = false;
	}

	private static void PreventIntranetCalls(Uri requestUri, SPContext context, string sharePointMarkValue, string appContextLoggingValue)
	{
		string absoluteUri = requestUri.AbsoluteUri;
		try
		{
			using (new SPSite(absoluteUri))
			{
				ULS.SendTraceTag(2367696u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "[SPWebRequest] Skipping intranet call prevention since the request is for content database. OutboundUrl='{0}'.", absoluteUri);
				return;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1353733u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "[SPWebRequest] An exception occurred while checking whether the request is for content database. OutboundUrl='{0}', Exception={1}.", absoluteUri, ex.ToString());
		}
		SPWeb web = context.Web;
		bool flag = ((web == null || !web.IsAppWeb) ? SPUtility.DisableIntranetCalls : SPUtility.DisableIntranetCallsFromApps);
		if (flag && CommonUtility.IsIntranetAddress(requestUri))
		{
			ULS.SendTraceTag(1340000u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "[SPWebRequest] Preventing an intranet call. Mark='{0}', App='{1}', OutboundUrl='{2}'.", sharePointMarkValue, appContextLoggingValue, absoluteUri);
			throw new SPException(SPResource.GetString("WebRequestRestrictedIntranetAccess", absoluteUri));
		}
	}
}
