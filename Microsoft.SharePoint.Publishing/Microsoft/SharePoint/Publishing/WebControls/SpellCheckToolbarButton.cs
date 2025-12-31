using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Represents the toolbar button that launches spell checking in Microsoft SharePoint Foundation forms.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[MdsCompliant(IsCompliant = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SpellCheckToolbarButton : FormButton
{
	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		SPWeb contextualWeb = ConsoleUtilities.ContextualWeb;
		string url = contextualWeb.Url;
		string text = SPHttpUtility.EcmaScriptStringLiteralEncode(CommonUtilities.ConcatUrls(url, "/_vti_bin/SpellCheck.asmx"));
		string text2 = SPHttpUtility.EcmaScriptStringLiteralEncode(SPUtility.GetWebLayoutsFolder(contextualWeb) + "SpellChecker.aspx");
		base.ImageUrl = "/_layouts/" + SPContext.Current.Web.Language.ToString(CultureInfo.InvariantCulture) + "/images/rte2spchk.gif";
		base.NavigateUrl = "javascript:SpellCheckEntirePageWithExplicitLanguage('" + text + "', '" + text2 + "', false, " + SpellerLanguages.Default + ");";
		base.Text = string.Format(CultureInfo.CurrentCulture, Resources.GetString("CheckSpelling"));
	}

	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (SPContext.Current.Web.UIVersion > 3)
		{
			Controls.Add(new SpellCheckV4Action());
		}
	}

	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		ScriptLink.Register(Page, "SpellCheckEntirePage.js", SPUtility.ContextCompatibilityLevel < 15);
	}

	/// <summary>Initializes a new instance of the SpellCheckToolbarButton object.</summary>
	public SpellCheckToolbarButton()
	{
	}
}
