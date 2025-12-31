using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class SpecialTermActionHandler : Control, IPostBackEventHandler
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public const string EditCommand = "edit";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public const string DeleteCommand = "delete";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public const string m_strSpecialTerm = "SpecialTermKeyword";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public SpecialTermActionHandler()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="itm"></param>
	/// <param name="strAction"></param>
	public void HookupMenuItemToAction(HtmlMenuItem itm, string strAction)
	{
		string text = strAction + ";SpecialTermKeyword";
		string postBackEventReference = Page.ClientScript.GetPostBackEventReference(this, text);
		if ("delete".Equals(strAction, StringComparison.OrdinalIgnoreCase))
		{
			itm.ScriptFunc = "ConfirmDelete('" + SPHttpUtility.EcmaScriptStringLiteralEncode(text) + "')";
		}
		else
		{
			itm.ScriptFunc = postBackEventReference;
		}
		itm.ScriptFuncReplaceMode = true;
		itm.Parameters = "SpecialTermKeyword";
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		string key = "SpecialTermActionHandler.DeletePrompt";
		if (!Page.ClientScript.IsClientScriptBlockRegistered(key))
		{
			string postBackEventReference = Page.ClientScript.GetPostBackEventReference(this, "%1");
			string text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_DeletePrompt_Text);
			string script = "                \r\n<script language=\"javascript\">\r\n    function ConfirmDelete(strArguments)\r\n    {\r\n        if (confirm('" + text + "'))\r\n        {\r\n            " + postBackEventReference.Replace("'%1'", "strArguments") + ";\r\n        }\r\n    }\r\n    \r\n</script>";
			Page.ClientScript.RegisterClientScriptBlock(GetType(), key, script);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="eventArgument"></param>
	void IPostBackEventHandler.RaisePostBackEvent(string eventArgument)
	{
		if (string.IsNullOrEmpty(eventArgument))
		{
			return;
		}
		string[] array = eventArgument.Split(';');
		if (array.Length != 2)
		{
			return;
		}
		string text = array[0];
		if (text == null)
		{
			return;
		}
		string text2 = HttpUtility.UrlDecode(array[1]);
		if (text2 == null)
		{
			return;
		}
		try
		{
			Keyword keyword = null;
			try
			{
				string url = SPContext.Current.Web.Url;
				keyword = new Keywords((SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current), new Uri(url)).AllKeywords[text2];
			}
			catch
			{
				return;
			}
			if (text.Equals("edit", StringComparison.OrdinalIgnoreCase))
			{
				SPUtility.Redirect("Keyword.aspx?k=" + SPHttpUtility.UrlKeyValueEncode(text2), SPRedirectFlags.RelativeToLayoutsPage | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
			}
			else if (text.Equals("delete", StringComparison.OrdinalIgnoreCase))
			{
				keyword.Delete();
			}
			SPUtility.Redirect(SPUtility.OriginalServerRelativeRequestUrl, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
		catch
		{
			throw;
		}
	}
}
