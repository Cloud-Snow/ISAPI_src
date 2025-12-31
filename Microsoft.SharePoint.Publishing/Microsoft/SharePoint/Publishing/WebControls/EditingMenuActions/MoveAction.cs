using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides methods and properties required by the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.MoveAction" /> console action.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class MoveAction : ConsoleAction
{
	private const string MovePagePostBackEventArgument = "movePage";

	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.IsCheckedOutToCurrentUserFalse | DeleteAction.DeletePageRequiredStates;

	internal override AuthoringStatesEx RequiredStatesEx => AuthoringStatesEx.PageAccessedUsingFriendlyUrlFalse;

	/// <summary>Gets the SPBasePermissions object required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.AddListItems | SPBasePermissions.DeleteListItems;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl
	{
		get
		{
			if (ConsoleUtilities.IsDocLibListItem())
			{
				SPPageContentManager.RegisterHiddenField(Page, "MSO_AuthoringCopyDestination", string.Empty);
				string script = "function LaunchPickerForMove()\n{\nvar callback = function(dest){\nif (dest != null && dest != undefined && dest[0] != null)\n{\n document.getElementById(\"MSO_AuthoringCopyDestination\").value = dest[0];\n    " + Page.ClientScript.GetPostBackEventReference(this, "movePage") + ";\n}}; //End of callback\nLaunchPickerTreeDialog(\"SmtMoveTitle\",\"SmtMoveText\",\"\",\"\",\"" + ConsoleUtilities.ContextualSite.ServerRelativeUrl + "\",\"" + CopyAction.ThisListObjectId + "\",\"\",\"\",\"/_layouts/images/Copy16.gif\", \"" + CopyAction.ThisPageObjectId + "\", callback, \"\", \"\");\n\n}";
				SPPageContentManager.RegisterClientScriptBlock(Page, typeof(MoveAction), "pickerLaunchScript", script);
				ScriptLink.Register(Page, "PickerTreeDialog.js", SPUtility.ContextCompatibilityLevel < 15);
				return "javascript:LaunchPickerForMove()";
			}
			return ConsoleUtilities.DeadLink;
		}
	}

	/// <summary>Initializes this specific console action. </summary>
	public MoveAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("MovePage"));
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to pass to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "movePage"))
		{
			return;
		}
		try
		{
			if (EnsureItemSavedIfEditMode(forceSave: false))
			{
				string destSmtObjectId = HttpContext.Current.Request.Form.Get("MSO_AuthoringCopyDestination");
				string[] sourceSmtObjectIds = new string[1] { CopyAction.ThisPageObjectId };
				ULS.SendTraceTag(929459320u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Retrieval of source and destination IDs succeeded.  About to move page: {0}", CommonUtilities.CurrentUri.OriginalString);
				SmtInvokeCommonOperations.MoveItems(sourceSmtObjectIds, destSmtObjectId, string.Empty);
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(929459321u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to move page: {0}", ex.Message);
			ConsoleNode actions = new ConsoleNode();
			ShowError(ex, new ConsoleError(ex.Message, actions));
		}
		finally
		{
			CachedObjectFactoryUtils.FlushCurrentItemCachedState();
		}
	}
}
