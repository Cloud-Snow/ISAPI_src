using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents an Exit Without Saving  console action, which exits a Web page without saving changes.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ExitWithoutSavingAction : ConsoleAction
{
	private const string ExitWithoutSavingPostBackEventArgument = "exitWithoutSaving";

	/// <summary>Gets the built-in permissions from the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> enumeration that are required to perform this console action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EmptyMask;

	/// <summary>Gets the URL to navigate to for this console action.</summary>
	public override string NavigateUrl
	{
		get
		{
			if (ConsoleUtilities.IsCurrentlyInSomeEditMode(Page))
			{
				return "javascript:if (confirm('" + SPHttpUtility.EcmaScriptStringLiteralEncode(string.Format(CultureInfo.CurrentUICulture, Resources.GetString("ExitNoSaveConfirmation"))) + "')) {" + Page.ClientScript.GetPostBackEventReference(this, "exitWithoutSaving") + "}";
			}
			return "javascript:" + Page.ClientScript.GetPostBackEventReference(this, "exitWithoutSaving");
		}
	}

	/// <summary>Gets the display text for this console action.</summary>
	public override string DisplayText
	{
		get
		{
			if (ConsoleUtilities.IsCurrentlyInSomeEditMode(Page))
			{
				return string.Format(CultureInfo.CurrentUICulture, Resources.GetString("ExitWithoutSaving"));
			}
			return string.Format(CultureInfo.CurrentUICulture, Resources.GetString("ExitWithoutSavingDisplayMode"));
		}
	}

	/// <summary>Initializes this specific console action.</summary>
	public ExitWithoutSavingAction()
	{
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to be passed to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (eventArgument == "exitWithoutSaving")
		{
			ULS.SendTraceTag(929459765u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Current page exited without saving: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
			ConsoleUtilities.CleanRedirect(CommonUtilities.CurrentUri.PathAndQuery, encodeUrl: false);
		}
	}
}
