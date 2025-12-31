using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides methods and properties required by the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.SpellCheckEntirePageAction" /> console action.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SpellCheckEntirePageAction : ConsoleAction
{
	private const string MainFunctionName = "SpellCheckEntirePageWithExplicitLanguage";

	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.EmptyMask;

	/// <summary>Gets the SPBasePermissions enumeration required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EditListItems;

	/// <summary>Gets or sets the URL to navigate to for this action.</summary>
	public override string NavigateUrl
	{
		get
		{
			ScriptLink.RegisterOnDemand(Page, "SpellCheckEntirePage.js", SPUtility.ContextCompatibilityLevel < 15);
			SPWeb contextualWeb = ConsoleUtilities.ContextualWeb;
			string url = contextualWeb.Url;
			string text = SPHttpUtility.EcmaScriptStringLiteralEncode(CommonUtilities.ConcatUrls(url, "/_vti_bin/SpellCheck.asmx"));
			string text2 = SPHttpUtility.EcmaScriptStringLiteralEncode(SPUtility.GetWebLayoutsFolder(contextualWeb) + "SpellChecker.aspx");
			return "javascript:SpellCheckEntirePageWithExplicitLanguage('" + text + "', '" + text2 + "', true, " + SpellerLanguages.Default + ")";
		}
	}

	/// <summary>Initializes this specific console action. </summary>
	public SpellCheckEntirePageAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentCulture, Resources.GetString("CheckSpelling"));
	}
}
