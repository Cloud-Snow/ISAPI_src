using System;
using System.Collections.Specialized;
using System.Globalization;
using System.Web;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;

namespace Microsoft.SharePoint.ApplicationServices;

internal static class SPApplicationRequestHelper
{
	private const string IsOAuthRequestVariableName = "IsOAuthRequest";

	private const string IdentityTypeVariableName = "OAuthIdentityType";

	public static bool IsOAuthRequest(HttpContextBase context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		string value = context.Request.ServerVariables["IsOAuthRequest"];
		if (string.IsNullOrWhiteSpace(value))
		{
			return false;
		}
		return true;
	}

	public static bool IsOAuthRequest(HttpContext context)
	{
		return IsOAuthRequest(new HttpContextWrapper(context));
	}

	public static void SetIsOAuthRequest(HttpRequest request)
	{
		if (request == null)
		{
			throw new ArgumentNullException("request");
		}
		request.ServerVariables["IsOAuthRequest"] = true.ToString();
	}

	public static SPIncomingOAuthIdentityType IncomingOAuthIdentityType(HttpContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		string text = context.Request.ServerVariables["OAuthIdentityType"];
		if (string.IsNullOrWhiteSpace(text))
		{
			return SPIncomingOAuthIdentityType.NotSet;
		}
		if (!int.TryParse(text, out var result))
		{
			throw new InvalidOperationException("");
		}
		return (SPIncomingOAuthIdentityType)result;
	}

	public static void SetIncomingOAuthIdentityType(HttpRequest request, SPIncomingOAuthIdentityType identityType)
	{
		if (request == null)
		{
			throw new ArgumentNullException("request");
		}
		NameValueCollection serverVariables = request.ServerVariables;
		int num = (int)identityType;
		serverVariables["OAuthIdentityType"] = num.ToString(CultureInfo.InvariantCulture);
	}

	public static bool IsApplicationRequest(HttpContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		SPIncomingOAuthIdentityType sPIncomingOAuthIdentityType = IncomingOAuthIdentityType(context);
		if (IsOAuthRequest(context))
		{
			if (sPIncomingOAuthIdentityType != SPIncomingOAuthIdentityType.UserAndApplication)
			{
				return sPIncomingOAuthIdentityType == SPIncomingOAuthIdentityType.ApplicationOnly;
			}
			return true;
		}
		return false;
	}

	public static bool IsWorkflowRequest(HttpContext context)
	{
		if (context == null || context.Request == null)
		{
			return false;
		}
		if (IsApplicationRequest(context))
		{
			return !string.IsNullOrEmpty(context.Request.Headers["client-request-id"]);
		}
		return false;
	}

	public static void Send401OAuthChallenge(HttpApplication httpApplication)
	{
		if (httpApplication == null)
		{
			throw new ArgumentNullException("httpApplication");
		}
		if (httpApplication.Response == null)
		{
			throw new ArgumentException(null, "httpApplication");
		}
		SPOAuthHttpChallenge.SetOAuthChallenge(httpApplication.Response);
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AuthZenSuspendedFeaturesHeader))
		{
			SPSuspendedFeaturesHttpHeader.SetHeader(httpApplication.Response);
		}
		httpApplication.CompleteRequest();
	}

	public static bool IsOAuthHeader(string authorizationHeader)
	{
		if (string.IsNullOrWhiteSpace(authorizationHeader))
		{
			return false;
		}
		if (authorizationHeader.StartsWith("Bearer", StringComparison.OrdinalIgnoreCase))
		{
			return true;
		}
		return false;
	}
}
