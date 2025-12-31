using System;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.WebControls;

/// <summary>Provides a set of utilities to support creating quick links on the client.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class QuickLinkCreator
{
	private static Type m_Type = typeof(QuickLinkCreator);

	private QuickLinkCreator()
	{
	}

	/// <summary>Registers the necessary hidden fields and JavaScript on the page to support creating quick links.</summary>
	/// <param name="page">The <see cref="T:System.Web.UI.Page" /> object that represents the page that needs to be initialized.</param>
	public static void Initialize(Page page)
	{
		if (page != null && !SPPageContentManager.IsClientScriptBlockRegistered(page, "__QuickLinksScript__"))
		{
			SPPageContentManager.RegisterHiddenField(page, "QuickLinksTitle", "");
			SPPageContentManager.RegisterHiddenField(page, "QuickLinksUrl", "");
			SPPageContentManager.RegisterHiddenField(page, "QuickLinksType", "");
			SPPageContentManager.RegisterHiddenField(page, "QuickLinksGUID", "");
			SPPageContentManager.RegisterHiddenField(page, "QuickLinksReturnUrl", "");
			SPPageContentManager.RegisterHiddenField(page, "AddColleaguesId", "");
			SPPageContentManager.RegisterClientScriptBlock(page, m_Type, "__QuickLinksScript__", QuickLinksScriptGen());
		}
	}

	private static string QuickLinksScriptGen()
	{
		try
		{
			SPServiceContext current = SPServiceContext.Current;
			Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(current);
			Guid partitionID = rawPartitionID;
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(current);
			string mySitePortalUrl = proxy.GetMySitePortalUrl(ServerApplication.CurrentUrlZone, partitionID);
			if (string.IsNullOrEmpty(mySitePortalUrl))
			{
				return string.Empty;
			}
			SPControl.GetContextWeb(HttpContext.Current);
			string scriptLiteralToEncode = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(mySitePortalUrl) + SPUtility.ContextLayoutsFolder + "/QuickLinks.aspx?Mode=Link";
			string scriptLiteralToEncode2 = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(mySitePortalUrl) + SPUtility.ContextLayoutsFolder + "/QuickLinks.aspx?Mode=Person";
			StringBuilder stringBuilder = new StringBuilder(1024);
			stringBuilder.Append("function AddToQuickLinksAuto(Type)");
			stringBuilder.Append("{");
			stringBuilder.Append("   var theform = document.forms[0];");
			stringBuilder.Append("   theform.QuickLinksTitle.value = document.getElementById('onetidPageTitle').innerText;");
			stringBuilder.Append("   theform.QuickLinksUrl.value = window.location.href;");
			stringBuilder.Append("   theform.QuickLinksType.value = Type;");
			stringBuilder.Append("   theform.action=\"" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "\";");
			stringBuilder.Append("   theform.target=\"_self\";");
			stringBuilder.Append("   theform.submit();");
			stringBuilder.Append("}");
			stringBuilder.Append("function AddToQuickLinks(Title, URL, Type)");
			stringBuilder.Append("{");
			stringBuilder.Append("   var theform = document.forms[0];");
			stringBuilder.Append("   theform.QuickLinksTitle.value = Title;");
			stringBuilder.Append("   theform.QuickLinksUrl.value = URL;");
			stringBuilder.Append("   theform.QuickLinksType.value = Type;");
			stringBuilder.Append("   theform.action=\"" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "\";");
			stringBuilder.Append("   theform.target=\"_self\";");
			stringBuilder.Append("   theform.submit();");
			stringBuilder.Append("}");
			stringBuilder.Append("function AddToQuickLinksRedirect(Title, URL, Type, Redirect)");
			stringBuilder.Append("{");
			stringBuilder.Append("   var theform = document.forms[0];");
			stringBuilder.Append("   theform.QuickLinksTitle.value = Title;");
			stringBuilder.Append("   theform.QuickLinksUrl.value = URL;");
			stringBuilder.Append("   theform.QuickLinksType.value = Type;");
			stringBuilder.Append("   theform.ReturnUrl.value = Redirect;");
			stringBuilder.Append("   theform.action=\"" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "\";");
			stringBuilder.Append("   theform.target=\"_self\";");
			stringBuilder.Append("   theform.submit();");
			stringBuilder.Append("}");
			stringBuilder.Append("function AddIDToQuickLinks(ID, Type)");
			stringBuilder.Append("{");
			stringBuilder.Append("   var theform = document.forms[0];");
			stringBuilder.Append("   theform.QuickLinksGUID.value = ID;");
			stringBuilder.Append("   theform.QuickLinksType.value = Type;");
			stringBuilder.Append("   theform.action=\"" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "\";");
			stringBuilder.Append("   theform.target=\"_self\";");
			stringBuilder.Append("   theform.submit();");
			stringBuilder.Append("}");
			stringBuilder.Append("function AddToQuickLinksGenericRedirect(ID, Title, URL, Type, Redirect)");
			stringBuilder.Append("{");
			stringBuilder.Append("   var theform = document.forms[0];");
			stringBuilder.Append("   theform.QuickLinksGUID.value = ID;");
			stringBuilder.Append("   theform.QuickLinksTitle.value = Title;");
			stringBuilder.Append("   theform.QuickLinksUrl.value = URL;");
			stringBuilder.Append("   theform.QuickLinksType.value = Type;");
			stringBuilder.Append("   theform.ReturnUrl.value = Redirect;");
			stringBuilder.Append("   theform.action=\"" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "\";");
			stringBuilder.Append("   theform.target=\"_self\";");
			stringBuilder.Append("   theform.submit();");
			stringBuilder.Append("}");
			stringBuilder.Append("function AddToColleagues(ColleagueId)");
			stringBuilder.Append("{");
			stringBuilder.Append("   var theform = document.forms[0];");
			stringBuilder.Append("   theform.AddColleaguesId.value = ColleagueId;");
			stringBuilder.Append("   theform.QuickLinksType.value = '" + SPHttpUtility.EcmaScriptStringLiteralEncode("urn:content-class:SPSPeople") + "';");
			stringBuilder.Append("   theform.action=\"" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode2) + "\";");
			stringBuilder.Append("   theform.target=\"_self\";");
			stringBuilder.Append("   theform.submit();");
			stringBuilder.Append("}");
			return stringBuilder.ToString();
		}
		catch
		{
			return string.Empty;
		}
	}

	/// <summary>Returns the JavaScript used to submit the form to create the quick link with the specified title, URL, type and the JavaScript function that is called when the user clicks the quick link.</summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the JavaScript function used to submit the form to create the quick link.</returns>
	/// <param name="strTitle">The <see cref="T:System.String" /> object that represents the title of the quick link.</param>
	/// <param name="strUrl">The <see cref="T:System.String" /> object that represents the URL to which the quick link redirects.</param>
	/// <param name="strType">The <see cref="T:System.String" /> object that represents the type of the quick link.</param>
	/// <param name="strRedirectScript">The <see cref="T:System.String" /> object that represents the JavaScript function that is called when the user clicks the quick link.</param>
	public static string GetLink(string strTitle, string strUrl, string strType, string strRedirectScript)
	{
		if (BrowserInfo.NeedsExtraEncoding())
		{
			strTitle = BrowserInfo.EncodeScriptParameter(strTitle);
			strUrl = BrowserInfo.EncodeScriptParameter(strUrl);
		}
		return "javascript:AddToQuickLinksRedirect('" + SPHttpUtility.EcmaScriptStringLiteralEncode(strTitle) + "' , '" + SPHttpUtility.EcmaScriptStringLiteralEncode(strUrl) + "' , '" + SPHttpUtility.EcmaScriptStringLiteralEncode(strType) + "' , " + strRedirectScript + ")";
	}

	/// <summary>Returns the JavaScript used to submit the form to create the quick link with the specified title, URL, and type parameters.</summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the JavaScript function used to submit the form to create the quick link.</returns>
	/// <param name="strTitle">The <see cref="T:System.String" /> object that represents the title of the quick link.</param>
	/// <param name="strUrl"> The <see cref="T:System.String" /> object that represents the URL to which the quick link redirects.</param>
	/// <param name="strType">The <see cref="T:System.String" /> object that represents the type of the quick link.</param>
	public static string GetLink(string strTitle, string strUrl, string strType)
	{
		if (BrowserInfo.NeedsExtraEncoding())
		{
			strTitle = BrowserInfo.EncodeScriptParameter(strTitle);
			strUrl = BrowserInfo.EncodeScriptParameter(strUrl);
		}
		return "javascript:AddToQuickLinks('" + SPHttpUtility.EcmaScriptStringLiteralEncode(strTitle) + "' , '" + SPHttpUtility.EcmaScriptStringLiteralEncode(strUrl) + "' , '" + SPHttpUtility.EcmaScriptStringLiteralEncode(strType) + "')";
	}

	/// <summary>Returns the JavaScript used to submit the form to create the quick link with the specified title, URL, and type parameters.</summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the JavaScript function used to submit the form to create the quick link.</returns>
	/// <param name="strTitle">The <see cref="T:System.String" /> object that represents the title of the quick link.</param>
	/// <param name="strClientGetScript">This <see cref="T:System.String" /> object that represents the URL to which the quick link redirects.</param>
	/// <param name="strType">This <see cref="T:System.String" /> object that represents the type of the quick link.</param>
	public static string GetClientLink(string strTitle, string strClientGetScript, string strType)
	{
		if (BrowserInfo.NeedsExtraEncoding())
		{
			strTitle = BrowserInfo.EncodeScriptParameter(strTitle);
		}
		return "javascript:AddToQuickLinks('" + SPHttpUtility.EcmaScriptStringLiteralEncode(strTitle) + "' , " + strClientGetScript + " , '" + SPHttpUtility.EcmaScriptStringLiteralEncode(strType) + "')";
	}

	/// <summary>Returns the JavaScript used to submit the form to create the quick link with the specified title, URL, type and the JavaScript function that is called when the user clicks the quick link.</summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the JavaScript function used to submit the form to create the quick link.</returns>
	/// <param name="strTitle">The <see cref="T:System.String" /> object that represents the title of the quick link.</param>
	/// <param name="strClientGetScript">The <see cref="T:System.String" /> object that represents the URL to which the quick link redirects.</param>
	/// <param name="strType">The <see cref="T:System.String" /> object that represents the type of the quick link.</param>
	/// <param name="strRedirectScript">The <see cref="T:System.String" /> object that represents the JavaScript function that is called when the user clicks the quick link.</param>
	public static string GetClientLink(string strTitle, string strClientGetScript, string strType, string strRedirectScript)
	{
		if (BrowserInfo.NeedsExtraEncoding())
		{
			strTitle = BrowserInfo.EncodeScriptParameter(strTitle);
		}
		return "javascript:AddToQuickLinksRedirect('" + SPHttpUtility.EcmaScriptStringLiteralEncode(strTitle) + "' , " + strClientGetScript + " , '" + SPHttpUtility.EcmaScriptStringLiteralEncode(strType) + "' , " + strRedirectScript + ")";
	}

	/// <summary>Returns the JavaScript used to submit the form to create the quick link with the specified ID, title, URL, type and the JavaScript function that is called when the user clicks the quick link.</summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the JavaScript function used to submit the form to create the quick link.</returns>
	/// <param name="objID">The <see cref="T:System.Object" /> that represents the ID of the quick link.</param>
	/// <param name="strTitle">The <see cref="T:System.String" /> that represents the title of the quick link.</param>
	/// <param name="strClientGetScript">The <see cref="T:System.String" /> that represents the URL to which the quick link redirects.</param>
	/// <param name="strType">The <see cref="T:System.String" /> that represents the type of the quick link.</param>
	/// <param name="strRedirectScript">The <see cref="T:System.String" /> object that represents the JavaScript function that is called when the user clicks the quick link.</param>
	public static string GetClientLink(object objID, string strTitle, string strClientGetScript, string strType, string strRedirectScript)
	{
		if (BrowserInfo.NeedsExtraEncoding())
		{
			strTitle = BrowserInfo.EncodeScriptParameter(strTitle);
		}
		Guid guid = ((objID != null) ? StringUtility.ParseGuid(objID.ToString()) : Guid.Empty);
		return "javascript:AddToQuickLinksGenericRedirect('" + SPHttpUtility.EcmaScriptStringLiteralEncode(guid.ToString()) + "' , '" + SPHttpUtility.EcmaScriptStringLiteralEncode(strTitle) + "' , " + strClientGetScript + " , '" + SPHttpUtility.EcmaScriptStringLiteralEncode(strType) + "' , " + strRedirectScript + ")";
	}

	/// <summary>Returns the JavaScript used to submit the form to create the quick link with the specified ID and type parameters.</summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the JavaScript function used to submit the form to create the quick link.</returns>
	/// <param name="strGuid">The <see cref="T:System.String" /> object that represents the ID of the quick link.</param>
	/// <param name="strType">The <see cref="T:System.String" /> object that represents the type of the quick link.</param>
	public static string GetLink(string strGuid, string strType)
	{
		return "javascript:AddIDToQuickLinks('" + SPHttpUtility.EcmaScriptStringLiteralEncode(strGuid) + "', '" + SPHttpUtility.EcmaScriptStringLiteralEncode(strType) + "')";
	}

	/// <summary>Returns the JavaScript used to submit the form to create the colleague quick link with the specified account parameter.</summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the JavaScript function used to submit the form to create the colleague quick link.</returns>
	/// <param name="strAccountName">The <see cref="T:System.String" /> object that represents the account of a colleague.</param>
	public static string GetPersonLink(string strAccountName)
	{
		return "javascript:AddToColleagues('" + SPHttpUtility.EcmaScriptStringLiteralEncode(strAccountName) + "')";
	}

	/// <summary>Returns the JavaScript used to submit the form to create the quick link with the specified type parameter.</summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the JavaScript function used to submit the form to create the quick link.</returns>
	/// <param name="strType">The <see cref="T:System.String" /> object that represents the type of the quick link.</param>
	public static string GetLink(string strType)
	{
		return "javascript:AddToQuickLinksAuto('" + SPHttpUtility.EcmaScriptStringLiteralEncode(strType) + "')";
	}
}
