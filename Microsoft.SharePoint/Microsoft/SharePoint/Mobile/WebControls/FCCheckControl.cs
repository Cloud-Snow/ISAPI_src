using System;
using System.Collections.Specialized;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Mobile.WebControls;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class FCCheckControl
{
	private const string c_fccParameterName = "wdFCCState";

	private const string c_fccNormalPagePathParameterName = "normPath";

	private const string c_fccNormalCookieParameterName = "normCookie";

	private const string c_fccAdvancedPagePathParameterName = "advPath";

	private const string c_fccAdvancedCookieParameterName = "advCookie";

	private const string c_fccDefaultCookieParameterName = "defCookie";

	private const string c_fccIsSecureMobileRenderingEnabledParameterName = "isSecureMobileRenderingEnabled";

	private const string c_fccAuthKeyParameterName = "authKey";

	private const string c_fccAccessTokenParameterName = "accessToken";

	private const string c_fccAccessTokenTtlParameterName = "accessTokenTtl";

	private const string WopiOmAccessTokenParamName = "access_token";

	private const string WopiOmAccessTokenTtlParamName = "access_token_ttl";

	private const string WshiOmAuthKeyParamName = "ak";

	private string m_fccJsPath;

	private string m_cookieName;

	private FCCResultValue m_fccResult;

	public FCCResultValue Result => m_fccResult;

	public FCCheckControl(string fccJsPath, string cookieName)
	{
		m_fccJsPath = fccJsPath;
		m_cookieName = cookieName;
		m_fccResult = new FCCResultValue(Utility.TriState.NotSet, FCCAction.NotRunYet, string.Empty);
	}

	public void DoFCCheck(HttpRequest request, HttpResponse response, PageTypes pageType, string normalPagePath, string advancedPagePath, bool isSecureMobileRenderingEnabled = false)
	{
		normalPagePath = SetFCCQueryString(normalPagePath, Utility.TriState.False);
		advancedPagePath = SetFCCQueryString(advancedPagePath, Utility.TriState.True);
		MobileScriptManager mobileScriptManager = new MobileScriptManager();
		Utility.TriState triState = CheckFCCState(request);
		switch (triState)
		{
		case Utility.TriState.NotSet:
		{
			string codeBlock = "<meta http-equiv=\"refresh\" content=\"0;url=" + normalPagePath + "\" />";
			mobileScriptManager.RegisterNoScriptBlock(codeBlock);
			string value = m_cookieName + "=" + ConvertTriStateToString(Utility.TriState.True) + ";expires=Thu, 31-Dec-2099 23:59:59 GMT;path=/";
			string value2 = m_cookieName + "=" + ConvertTriStateToString(Utility.TriState.False) + ";expires=Thu, 31-Dec-2099 23:59:59 GMT;path=/";
			string value3 = m_cookieName + "=" + ConvertTriStateToString(Utility.TriState.False) + ";path=/";
			Utility.Javascript.FunctionBuilder functionBuilder = new Utility.Javascript.FunctionBuilder("fccParams");
			functionBuilder.AppendVariable("normPath", normalPagePath);
			functionBuilder.AppendVariable("advPath", advancedPagePath);
			functionBuilder.AppendVariable("normCookie", value2);
			functionBuilder.AppendVariable("advCookie", value);
			functionBuilder.AppendVariable("defCookie", value3);
			string value4 = string.Empty;
			string value5 = string.Empty;
			string value6 = string.Empty;
			string value7 = (isSecureMobileRenderingEnabled ? "1" : "0");
			if (request.Form.Count > 0)
			{
				value4 = request.Form["access_token"] ?? string.Empty;
				value5 = request.Form["access_token_ttl"] ?? string.Empty;
				value6 = request.Form["ak"] ?? string.Empty;
			}
			functionBuilder.AppendVariable("accessToken", value4);
			functionBuilder.AppendVariable("accessTokenTtl", value5);
			functionBuilder.AppendVariable("authKey", value6);
			functionBuilder.AppendVariable("isSecureMobileRenderingEnabled", value7);
			mobileScriptManager.RegisterJavaScriptBlock(functionBuilder.ToString());
			mobileScriptManager.RegisterJavaScriptExternalLink(m_fccJsPath);
			m_fccResult = new FCCResultValue(Utility.TriState.NotSet, FCCAction.PushFCCJavaScript, mobileScriptManager.GetScriptString());
			return;
		}
		case Utility.TriState.True:
			if ((pageType & PageTypes.AdvancedViewPage) == 0)
			{
				m_fccResult = new FCCResultValue(Utility.TriState.True, FCCAction.RedirectDirectly, advancedPagePath);
				return;
			}
			break;
		case Utility.TriState.False:
			if ((pageType & PageTypes.NormalViewPage) == 0)
			{
				m_fccResult = new FCCResultValue(Utility.TriState.False, FCCAction.RedirectDirectly, normalPagePath);
				return;
			}
			break;
		}
		m_fccResult = new FCCResultValue(triState, FCCAction.ByPass, string.Empty);
	}

	public void ProcessPushFCCJavaScript(HttpContext context, Page page, bool fSetDefaultCookie)
	{
		if (m_fccResult.Action != FCCAction.PushFCCJavaScript)
		{
			throw new InvalidOperationException();
		}
		if (fSetDefaultCookie)
		{
			SetAdvCookie(context.Response, Utility.TriState.False);
		}
		page.Controls.Clear();
		page.Controls.Add(new LiteralControl("<!DOCTYPE html PUBLIC \"-//W3C//DTD XHTML 1.0 Strict//EN\" \"http://www.w3.org/TR/xhtml1/DTD/xhtml1-strict.dtd\"><html><head><meta http-equiv=\"X-UA-Compatible\" content=\"IE=10\" />" + m_fccResult.HeadHtml + "</head></html>"));
		context.ApplicationInstance.CompleteRequest();
	}

	public void RemoveAdvCookie(HttpResponse response)
	{
		response.Cookies.Remove(m_cookieName);
	}

	private Utility.TriState CheckAdvCookie(HttpRequest request)
	{
		HttpCookie httpCookie = request.Cookies[m_cookieName];
		if (httpCookie == null)
		{
			return Utility.TriState.NotSet;
		}
		try
		{
			return Utility.ParseTriState(httpCookie.Value);
		}
		catch (ArgumentException)
		{
			return Utility.TriState.NotSet;
		}
	}

	private Utility.TriState CheckFCCState(HttpRequest request)
	{
		Utility.TriState triState = CheckQueryString(request);
		if (triState != Utility.TriState.NotSet)
		{
			return triState;
		}
		return CheckAdvCookie(request);
	}

	private void SetAdvCookie(HttpResponse response, Utility.TriState state)
	{
		HttpCookie httpCookie = new HttpCookie(m_cookieName);
		httpCookie.Path = "/";
		httpCookie.Value = ConvertTriStateToString(state);
		response.Cookies.Add(httpCookie);
	}

	private static Utility.TriState CheckQueryString(HttpRequest request)
	{
		string text = request.QueryString["wdFCCState"];
		if (text == null)
		{
			return Utility.TriState.NotSet;
		}
		try
		{
			return Utility.ParseTriState(text);
		}
		catch (ArgumentException)
		{
			return Utility.TriState.NotSet;
		}
	}

	private static string ConvertTriStateToString(Utility.TriState state)
	{
		switch (state)
		{
		case Utility.TriState.False:
		case Utility.TriState.True:
			return state.ToString("d");
		default:
			throw new InvalidOperationException("Invalid cookie state");
		}
	}

	private static string SetFCCQueryString(string rawUrl, Utility.TriState state)
	{
		string text = "wdFCCState=" + ConvertTriStateToString(state);
		int num = rawUrl.IndexOf('?');
		if (num < 0)
		{
			return rawUrl + "?" + text;
		}
		string text2 = rawUrl.Substring(0, num + 1);
		NameValueCollection nameValueCollection = HttpUtility.ParseQueryString(rawUrl.Substring(num + 1));
		nameValueCollection["wdFCCState"] = ConvertTriStateToString(state);
		return text2 + nameValueCollection.ToString();
	}
}
