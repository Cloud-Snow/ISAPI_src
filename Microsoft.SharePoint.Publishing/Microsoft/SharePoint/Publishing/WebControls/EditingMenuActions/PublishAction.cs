using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents a Publish console action, which publishes a Web page.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PublishAction : ConsoleAction
{
	internal const string PublishIcon = "/_layouts/images/cnspub16.gif";

	internal const string SubmitForApprovalIcon = "/_layouts/images/cnssfa16.gif";

	private const string PublishPostBackEventArgument = "publishPage";

	/// <summary>Gets the states required for this console action to be enabled.</summary>
	public override AuthoringStates RequiredStates => PublishActionRequiredStates;

	/// <summary>Gets the built-in permissions from the <see cref="T:Microsoft.SharePoint.SPBasePermissions" />  enumeration that are required to perform this console action.</summary>
	public override SPBasePermissions UserRights => PublishActionUserRights;

	/// <summary>Gets the URL to navigate to for this console action.</summary>
	public override string NavigateUrl => "javascript:" + Page.ClientScript.GetPostBackEventReference(this, "publishPage");

	/// <summary>Gets the display text for this action. Text varies according to the context.</summary>
	public override string DisplayText => PublishActionDisplayText;

	/// <summary>Gets the ImageUrl for this console action. URL varies according to the context.</summary>
	public override string ImageUrl => PublishActionImageUrl;

	internal static string PublishActionImageUrl
	{
		get
		{
			SPList contextualList = ConsoleUtilities.ContextualList;
			if (contextualList != null && contextualList.EnableModeration)
			{
				return "/_layouts/images/cnssfa16.gif";
			}
			return "/_layouts/images/cnspub16.gif";
		}
	}

	internal static AuthoringStates PublishActionRequiredStates => AuthoringStates.PageIsExpiredFalse | AuthoringStates.IsDocLibListItemTrue | AuthoringStates.IsCheckedOutToOtherUserFalse | AuthoringStates.InSharedView | AuthoringStates.IsMajorVersionFalse | AuthoringStates.IsScheduledStatusFalse | AuthoringStates.IsPendingApprovalFalse | AuthoringStates.IsApprovalWorkflowRunningFalse | AuthoringStates.SaveConflictExistsFalse | AuthoringStates.MinorVersionsEnabledTrue;

	internal static SPBasePermissions PublishActionUserRights => SPBasePermissions.EditListItems;

	internal static string PublishActionDisplayText
	{
		get
		{
			SPList contextualList = ConsoleUtilities.ContextualList;
			if (contextualList != null && contextualList.EnableModeration)
			{
				return string.Format(CultureInfo.CurrentUICulture, Resources.GetString("ConsolePublishContentApprovalEnabled"));
			}
			return string.Format(CultureInfo.CurrentUICulture, Resources.GetString("ConsolePublishContentApprovalDisabled"));
		}
	}

	/// <summary>Initializes this specific console action. </summary>
	public PublishAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("PublishPage"));
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to be passed to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "publishPage"))
		{
			return;
		}
		try
		{
			CmsSecurityUtilities.EnsureEvaluationNotExpired();
			if (!EnsureItemSavedIfEditMode(forceSave: false) || !ConsoleUtilities.GetIsSchedulingInformationValid())
			{
				return;
			}
			if (ConsoleUtilities.ContextualFile.CheckOutType != SPFile.SPCheckOutType.None)
			{
				if (!EnsureAllRequiredFieldsPopulated())
				{
					return;
				}
				ConsoleUtilities.ContextualFile.CheckIn(string.Empty);
				ULS.SendTraceTag(929459509u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Checked in current page: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
			}
			Guid defaultContentApprovalWorkflowId = ConsoleUtilities.ContextualListItem.ParentList.DefaultContentApprovalWorkflowId;
			if (defaultContentApprovalWorkflowId != Guid.Empty)
			{
				LaunchDefaultApprovalWorkflow(ConsoleUtilities.ContextualListItem, defaultContentApprovalWorkflowId, null);
				return;
			}
			if (ConsoleUtilities.ContextualList.EnableMinorVersions)
			{
				ConsoleUtilities.ContextualFile.Publish(string.Empty);
				ULS.SendTraceTag(929459510u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Published/Submitted current page: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
			}
			CleanRedirect(null);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(929459511u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to publish page: {0}", ex.Message);
			ConsoleNode consoleNode = new ConsoleNode();
			ConsoleNode consoleNode2 = new ConsoleNode(consoleNode);
			consoleNode2.Action = new ExitWithoutSavingAction();
			consoleNode2.Action.ID = "publishPageErrorActionExitNoSave";
			consoleNode.ChildConsoleNodes.Add(consoleNode2);
			ShowError(ex, new ConsoleError(ex.Message, consoleNode));
		}
		finally
		{
			CachedObjectFactoryUtils.FlushCurrentItemCachedState();
		}
	}

	internal static void LaunchDefaultApprovalWorkflow(SPListItem item, Guid approvalWorkflowId, string sourceParam)
	{
		SPList parentList = item.ParentList;
		if (parentList.WorkflowAssociations.UpdateAssociationsToLatestVersion())
		{
			using SPWeb sPWeb = parentList.ParentWeb.Site.OpenWeb(parentList.ParentWeb.ID);
			SPList list = sPWeb.GetList(parentList.RootFolder.ServerRelativeUrl);
			approvalWorkflowId = list.DefaultContentApprovalWorkflowId;
		}
		string url = (string.IsNullOrEmpty(sourceParam) ? CommonUtilities.CurrentUri.PathAndQuery : sourceParam);
		ConsoleUtilities.CleanRedirect(SiteAdminUrls.GetUrl(SiteAdminPages.WorkflowInitiation) + "?List=" + SPHttpUtility.UrlKeyValueEncode(item.ParentList.ID.ToString()) + "&ID=" + SPHttpUtility.UrlKeyValueEncode(item.ID.ToString(CultureInfo.InvariantCulture)) + "&TemplateId=" + SPHttpUtility.UrlKeyValueEncode(approvalWorkflowId.ToString()) + "&Source=" + SPHttpUtility.UrlKeyValueEncode(ConsoleUtilities.RemoveAuthoringErrors(ConsoleUtilities.CleanDisplayModeUrl(url))), encodeUrl: true, endResponse: true);
	}

	private static void CleanRedirect(string sourceParam)
	{
		string url = (string.IsNullOrEmpty(sourceParam) ? CommonUtilities.CurrentUri.PathAndQuery : sourceParam);
		ConsoleUtilities.CleanRedirect(url, encodeUrl: false);
	}

	/// <summary>Specifies whether the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ModifyWebPartsNode" /> object is enabled regardless of the restrictions defined in the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> enumeration.</summary>
	/// <returns>A Boolean value that represents whether to enable the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ModifyPagesLibrarySettingsAction" /> object.If this object can be enabled, the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.RequiredStates" /> property is checked against the current state of the page.</returns>
	/// <param name="currentState">Specifies the bitmask of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> class that represents the current state of the page.</param>
	public override bool IsCurrentlyEnabled(AuthoringStates currentState)
	{
		return PublishActionIsCurrentlyEnabled(Page);
	}

	internal static bool PublishActionIsCurrentlyEnabled(Page page)
	{
		AuthoringStates currentState = ConsoleNode.CurrentState(page);
		if ((ConsoleNode.IsValidStateForNode(AuthoringStates.InEditModeTrue | AuthoringStates.IsCheckedOutToOtherUserFalse, currentState) || ConsoleNode.IsValidStateForNode(AuthoringStates.IsCheckedOutToCurrentUserTrue, currentState)) && ConsoleNode.IsValidStateForNode(AuthoringStates.InSharedView | AuthoringStates.SaveConflictExistsFalse | AuthoringStates.MinorVersionsEnabledTrue, currentState))
		{
			return true;
		}
		return ConsoleNode.IsValidStateForNode(PublishActionRequiredStates, currentState);
	}
}
