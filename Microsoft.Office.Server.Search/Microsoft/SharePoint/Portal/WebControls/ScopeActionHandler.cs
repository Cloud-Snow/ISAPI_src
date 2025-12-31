using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Internal.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The ScopeActionHandler class is no longer supported and will be removed in a future release.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ScopeActionHandler : Control, IPostBackEventHandler
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public const string EditText = "edit";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public const string MakeCopyText = "makecopy";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public const string DeleteText = "delete";

	internal const string ScopeIDParam = "scope";

	private ScopesManager scopesManager;

	private SearchServiceApplication searchApp;

	private bool bSiteAdmin;

	internal ScopeActionHandler(ScopesManager scopesManager, SearchServiceApplication searchApp)
	{
		this.scopesManager = scopesManager;
		this.searchApp = searchApp;
		bSiteAdmin = null == this.searchApp;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="menuItem"></param>
	/// <param name="action"></param>
	public void HookUpMenuItemToAction(HtmlMenuItem menuItem, string action)
	{
		string scriptLiteralToEncode = action + ";scope";
		if (action.Equals("edit", StringComparison.OrdinalIgnoreCase) || action.Equals("makecopy", StringComparison.OrdinalIgnoreCase))
		{
			menuItem.ScriptFunc = "PerformAction('" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "')";
		}
		else if (action.Equals("delete", StringComparison.OrdinalIgnoreCase))
		{
			menuItem.ScriptFunc = "ConfirmDelete('" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "')";
		}
		menuItem.ScriptFuncReplaceMode = true;
		menuItem.Parameters = "scope";
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		string key = "ScopeActionHandler.DeletePrompt";
		if (!Page.ClientScript.IsClientScriptBlockRegistered(key))
		{
			string postBackEventReference = Page.ClientScript.GetPostBackEventReference(this, "%1");
			string scriptLiteralToEncode = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.Scopes_DeletePrompt_Text);
			string script = "\r\n                        <script language=\"javascript\">\r\n                            function PerformAction(arguments)\r\n                            {\r\n                                " + postBackEventReference.Replace("'%1'", "arguments") + ";\r\n                            }\r\n \r\n                            function ConfirmDelete(strArguments)\r\n                            {\r\n                                if (confirm('" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "'))\r\n                                {\r\n                                    " + postBackEventReference.Replace("'%1'", "strArguments") + ";\r\n                                }\r\n                            }\r\n                        </script>";
			Page.ClientScript.RegisterClientScriptBlock(GetType(), key, script);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="eventArgument"></param>
	void IPostBackEventHandler.RaisePostBackEvent(string eventArgument)
	{
		int num = eventArgument.IndexOf(";");
		if (-1 == num)
		{
			return;
		}
		string text = eventArgument.Substring(0, num);
		int num2 = int.Parse(eventArgument.Substring(num + 1), CultureInfo.InvariantCulture);
		using (PortalApplication.BeginSecurityContext())
		{
			if (text.Equals("edit", StringComparison.OrdinalIgnoreCase))
			{
				if (null == searchApp)
				{
					SPUtility.Redirect("viewscopesettings.aspx?scope=" + num2, SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current);
				}
				else
				{
					SPUtility.Redirect(SearchApplicationAdminPageBase.FormatPageUrl("viewscopesettings.aspx?scope=" + num2, searchApp), SPRedirectFlags.Static | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
				}
				return;
			}
			if (text.Equals("makecopy", StringComparison.OrdinalIgnoreCase))
			{
				MakeCopy(scopesManager.AllScopes[num2]);
			}
			else if (text.Equals("delete", StringComparison.OrdinalIgnoreCase))
			{
				Scope scope = scopesManager.AllScopes[num2];
				scope.Delete();
			}
			SPUtility.Redirect(SPUtility.OriginalServerRelativeRequestUrl, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
	}

	private void MakeCopy(Scope scope)
	{
		SPSite sPSite = (bSiteAdmin ? SPContext.Current.Site : null);
		Scope scope2 = null;
		int num = 1;
		string text = scope.Name;
		string text2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ViewScopes_MakeCopy_Prefix_Text);
		string text3 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ViewScopes_MakeCopy_Suffix_Text);
		string text4 = string.Empty;
		while (true)
		{
			int num2 = text2.Length + text4.Length + text3.Length;
			if (num2 + text.Length > ScopesManager.MaxCharactersInName)
			{
				text = text.Substring(0, ScopesManager.MaxCharactersInName - num2);
			}
			try
			{
				scope2 = scopesManager.AllScopes.Create(text2 + text4 + text3 + text, scope.Description, (sPSite != null) ? new Uri(sPSite.Url) : null, scope.DisplayInAdminUI, scope.AlternateResultsPage, scope.CompilationType, scope.Filter);
			}
			catch (ArgumentException)
			{
				goto IL_00cb;
			}
			break;
			IL_00cb:
			num++;
			text4 = "(" + num + ") ";
		}
		foreach (ScopeRule rule in scope.Rules)
		{
			switch (rule.RuleType)
			{
			case ScopeRuleType.AllContent:
				scope2.Rules.CreateAllContentRule();
				break;
			case ScopeRuleType.Url:
			{
				UrlScopeRule urlScopeRule = rule as UrlScopeRule;
				scope2.Rules.CreateUrlRule(urlScopeRule.FilterBehavior, urlScopeRule.UrlRuleType, urlScopeRule.MatchingString);
				break;
			}
			case ScopeRuleType.PropertyQuery:
			{
				PropertyQueryScopeRule propertyQueryScopeRule = rule as PropertyQueryScopeRule;
				scope2.Rules.CreatePropertyQueryRule(propertyQueryScopeRule.FilterBehavior, propertyQueryScopeRule.Property, propertyQueryScopeRule.Value);
				break;
			}
			}
		}
	}
}
