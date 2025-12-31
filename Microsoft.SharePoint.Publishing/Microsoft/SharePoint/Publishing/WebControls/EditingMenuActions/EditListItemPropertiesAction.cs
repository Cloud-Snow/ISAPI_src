using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class EditListItemPropertiesAction : ConsoleAction
{
	private const string EditListItemPropertiesPostBackEventArgument = "editListItemProperties";

	/// <returns>Returns 
	/// <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" />
	/// .</returns>
	public override AuthoringStates RequiredStates => AuthoringStates.IsCheckedOutToOtherUserFalse | AuthoringStates.InSharedView | AuthoringStates.SaveConflictExistsFalse;

	/// <returns>Returns 
	/// <see cref="T:Microsoft.SharePoint.SPBasePermissions" />
	/// .</returns>
	public override SPBasePermissions UserRights => SPBasePermissions.EditListItems;

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public override string NavigateUrl
	{
		get
		{
			if (ConsoleUtilities.FormContextMode == SPControlMode.Edit && !ConsoleUtilities.IsCheckedOutToCurrentUser(ConsoleUtilities.ContextualFile))
			{
				return GetConfirmJSWithPageHead("EditPropertiesPageNotCheckedOutSaveWarning", "editListItemProperties");
			}
			return "javascript:" + Page.ClientScript.GetPostBackEventReference(this, "editListItemProperties");
		}
	}

	public EditListItemPropertiesAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("EditProperties"));
	}

	/// <param name="eventArgument"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "editListItemProperties"))
		{
			return;
		}
		try
		{
			if (EnsureItemSavedIfEditMode(forceSave: false))
			{
				SPListItem contextualListItem = ConsoleUtilities.ContextualListItem;
				if (contextualListItem == null)
				{
					ULS.SendTraceTag(946549362u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Couldn't edit list item properties of current page: {0}, because list item was null", CommonUtilities.CurrentUri.AbsoluteUri);
					throw new SPException();
				}
				string urlForListItemEditPage = PublishingObjectStatus.GetUrlForListItemEditPage(contextualListItem, isReusableContent: false, editMode: true);
				ULS.SendTraceTag(946549363u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Console: Current list item whose properties are being edited: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
				urlForListItemEditPage = ConsoleUtilities.AddQueryStringParameterToUrl(urlForListItemEditPage, "Source", SPHttpUtility.UrlKeyValueEncode(ConsoleUtilities.CleanDisplayModeUrl(CommonUtilities.CurrentUri.PathAndQuery)));
				ConsoleUtilities.CleanRedirect(urlForListItemEditPage);
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(946549364u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to edit list item properties for page: {0}", ex.Message);
			ConsoleNode consoleNode = new ConsoleNode();
			ConsoleNode consoleNode2 = new ConsoleNode(consoleNode);
			consoleNode2.Action = new ExitWithoutSavingAction();
			consoleNode2.Action.ID = "editListItemPropertiesErrorActionExitNoSave";
			consoleNode.ChildConsoleNodes.Add(consoleNode2);
			ShowError(ex, new ConsoleError(ex.Message, consoleNode));
		}
		finally
		{
			CachedObjectFactoryUtils.FlushCurrentItemCachedState();
		}
	}
}
