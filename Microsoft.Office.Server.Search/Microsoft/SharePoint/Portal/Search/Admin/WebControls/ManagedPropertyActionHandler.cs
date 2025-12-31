using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Internal.UI;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.Search.Admin.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The ManagedPropertyActionHandler class is no longer supported and will be removed in a future release.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class ManagedPropertyActionHandler : Control, IPostBackEventHandler
{
	public const string EditMapPropertyText = "editmap";

	public const string DeleteText = "delete";

	internal const string PropertyIDParam = "property";

	private Schema schemaManager;

	private PageLevelError pageLevelError;

	public ManagedPropertyActionHandler(PageLevelError pageLevelError, Schema schemaManager)
	{
		this.schemaManager = schemaManager;
		this.pageLevelError = pageLevelError;
	}

	public void HookUpMenuItemToAction(HtmlMenuItem menuItem, string action)
	{
		string scriptLiteralToEncode = action + ";property";
		if (action.Equals("editmap", StringComparison.OrdinalIgnoreCase))
		{
			menuItem.ScriptFunc = "PerformAction('" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "')";
		}
		else if (action.Equals("delete", StringComparison.OrdinalIgnoreCase))
		{
			menuItem.ScriptFunc = "ConfirmDelete('" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "')";
		}
		menuItem.ScriptFuncReplaceMode = true;
		menuItem.Parameters = "property";
	}

	protected override void OnPreRender(EventArgs e)
	{
		string key = "ManagedPropertyActionHandler.DeletePrompt";
		if (!Page.ClientScript.IsClientScriptBlockRegistered(key))
		{
			string postBackEventReference = Page.ClientScript.GetPostBackEventReference(this, "%1");
			string scriptLiteralToEncode = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManagedProperty_DeleteConfirm_Text);
			string script = "\r\n                    <script defer language=\"javascript\">\r\n                        function PerformAction(arguments)\r\n                        {\r\n                            " + postBackEventReference.Replace("'%1'", "arguments") + ";\r\n                        }\r\n\r\n                        function ConfirmDelete(strArguments)\r\n                        {\r\n                            if (confirm('" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "'))\r\n                            {\r\n                                " + postBackEventReference.Replace("'%1'", "strArguments") + ";\r\n                            }\r\n                        }\r\n                    </script>";
			Page.ClientScript.RegisterClientScriptBlock(GetType(), key, script);
		}
	}

	void IPostBackEventHandler.RaisePostBackEvent(string eventArgument)
	{
		int num = eventArgument.IndexOf(";");
		if (-1 == num)
		{
			return;
		}
		string text = eventArgument.Substring(0, num);
		string text2 = eventArgument.Substring(num + 1);
		using (PortalApplication.BeginSecurityContext())
		{
			if (text.Equals("editmap", StringComparison.OrdinalIgnoreCase))
			{
				SPUtility.Redirect(SearchApplicationAdminPageBase.FormatPageUrl("managedproperty.aspx?property=" + SPHttpUtility.UrlKeyValueEncode(text2), schemaManager.SearchApplication), SPRedirectFlags.Static, HttpContext.Current);
				return;
			}
			if (text.Equals("delete", StringComparison.OrdinalIgnoreCase))
			{
				ManagedProperty managedProperty = schemaManager.AllManagedProperties[text2];
				if (managedProperty.DeleteDisallowed)
				{
					pageLevelError.ErrorTextLocId = LocStringId.ManagedProperty_Error_DeleteDisallowed_Text;
					return;
				}
				managedProperty.DeleteAllMappings();
				managedProperty.Delete();
			}
			SPUtility.Redirect(SPUtility.OriginalServerRelativeRequestUrl, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
	}
}
