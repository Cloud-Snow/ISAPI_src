using System;
using System.Web;
using Microsoft.SharePoint.ApplicationServices;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;

namespace Microsoft.SharePoint.Client;

internal static class CrossOriginResourceSharingUtil
{
	private const string OriginHeaderName = "Origin";

	private const string AllowOriginHeaderName = "Access-Control-Allow-Origin";

	private const string AllowOriginHeaderDefaultValue = "*";

	private const string MaxAgeHeaderName = "Access-Control-Max-Age";

	private const string MaxAgeHeaderDefaultValue = "2592000";

	private const string RequestHeadersHeaderName = "Access-Control-Request-Headers";

	private const string AllowHeadersHeaderName = "Access-Control-Allow-Headers";

	private const string RequestMethodHeaderName = "Access-Control-Request-Method";

	private const string AllowMethodsHeaderName = "Access-Control-Allow-Methods";

	private const string AllowMethodsHeaderDefaultValue = "GET, POST, PUT, DELETE, OPTIONS, HEAD, TRACE, CONNECT, PATCH, MERGE";

	private static void AddAccessControlHeaders(HttpResponseBase httpResponse)
	{
		if (httpResponse == null)
		{
			throw new ArgumentNullException("httpResponse");
		}
		ULS.SendTraceTag(6640474u, ULSCat.msoulscat_WSS_Csom, ULSTraceLevel.Medium, "Adding response headers to CORS request.");
		httpResponse.Headers.Set("Access-Control-Allow-Origin", "*");
		httpResponse.Headers.Set("Access-Control-Max-Age", "2592000");
	}

	private static bool AreSameOrigin(Uri first, Uri second)
	{
		return first.Authority.Equals(second.Authority, StringComparison.InvariantCultureIgnoreCase);
	}

	internal static bool IsCrossOriginRequest(HttpRequestBase request)
	{
		if (request == null)
		{
			throw new ArgumentNullException("request");
		}
		string uriString = request.Headers.Get("Origin");
		if (Uri.TryCreate(uriString, UriKind.Absolute, out var result) && !AreSameOrigin(request.Url, result))
		{
			return true;
		}
		return false;
	}

	private static bool IsPreflightRequest(HttpRequestBase request)
	{
		if (request.HttpMethod.Equals("OPTIONS", StringComparison.InvariantCultureIgnoreCase))
		{
			return !string.IsNullOrWhiteSpace(request.Headers.Get("Access-Control-Request-Method"));
		}
		return false;
	}

	private static void ProcessPreflightRequest(HttpContextBase httpContext)
	{
		ULS.SendTraceTag(6640475u, ULSCat.msoulscat_WSS_Csom, ULSTraceLevel.Medium, "Processing CORS Preflight request.");
		httpContext.Response.Headers.Add("Access-Control-Allow-Methods", "GET, POST, PUT, DELETE, OPTIONS, HEAD, TRACE, CONNECT, PATCH, MERGE");
		string text = httpContext.Request.Headers.Get("Access-Control-Request-Headers");
		if (!string.IsNullOrWhiteSpace(text))
		{
			ULS.SendTraceTag(6640476u, ULSCat.msoulscat_WSS_Csom, ULSTraceLevel.Medium, "Headers : '{0}' have been request for CORS usage by the browser.", text);
			httpContext.Response.Headers.Add("Access-Control-Allow-Headers", text);
		}
	}

	internal static bool ProcessCrossOriginRequest(HttpContextBase httpContext)
	{
		if (httpContext == null)
		{
			throw new ArgumentNullException("httpContext");
		}
		if (DarkDeploymentUtility.IsFeatureEnabled(ExpFeatureId.CrossOriginResourceSharing, null, null))
		{
			return ProcessCrossOriginRequestInternal(httpContext);
		}
		return false;
	}

	internal static bool ProcessCrossOriginRequestInternal(HttpContextBase httpContext)
	{
		if (IsCrossOriginRequest(httpContext.Request))
		{
			ULS.SendTraceTag(6640477u, ULSCat.msoulscat_WSS_Csom, ULSTraceLevel.Medium, "Request is a Cross-Origin request. Origin is : '{0}'. Host is : {1}", httpContext.Request.Headers.Get("Origin"), httpContext.Request.Url);
			AddAccessControlHeaders(httpContext.Response);
			if (IsPreflightRequest(httpContext.Request))
			{
				ProcessPreflightRequest(httpContext);
				return true;
			}
			if (!SPApplicationRequestHelper.IsOAuthRequest(httpContext))
			{
				ULS.SendTraceTag(6640478u, ULSCat.msoulscat_WSS_Csom, ULSTraceLevel.Medium, "Request is a Cross-Origin request not using OAuth for authentication. Returning 403");
				httpContext.Response.StatusCode = 403;
				httpContext.Response.StatusDescription = "Forbidden";
				return true;
			}
		}
		return false;
	}
}
