using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides methods and properties required by the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.PublishWithCommentAction" /> console action.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PublishWithCommentAction : ConsoleAction
{
	private const string PublishWithCommentPostBackEventArgument = "publishPageWithComment";

	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => PublishAction.PublishActionRequiredStates;

	/// <summary>Gets the SPBasePermissions required to perform this action.</summary>
	public override SPBasePermissions UserRights => PublishAction.PublishActionUserRights;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl => "javascript:" + Page.ClientScript.GetPostBackEventReference(this, "publishPageWithComment");

	/// <summary>Gets the image URL for this action.</summary>
	public override string ImageUrl => PublishAction.PublishActionImageUrl;

	/// <summary>Gets the display text for this action. The text varies according to the context.</summary>
	public override string DisplayText
	{
		get
		{
			SPList contextualList = ConsoleUtilities.ContextualList;
			if (contextualList != null && contextualList.EnableModeration)
			{
				return string.Format(CultureInfo.CurrentUICulture, Resources.GetString("ConsolePublishWithCommentContentApprovalEnabled"));
			}
			return string.Format(CultureInfo.CurrentUICulture, Resources.GetString("ConsolePublishWithCommentContentApprovalDisabled"));
		}
	}

	/// <summary>Initializes this specific console action. </summary>
	public PublishWithCommentAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("PublishPage"));
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to pass to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "publishPageWithComment"))
		{
			return;
		}
		try
		{
			SPFile contextualFile = ConsoleUtilities.ContextualFile;
			CmsSecurityUtilities.EnsureEvaluationNotExpired();
			if (!EnsureItemSavedIfEditMode(forceSave: false) || !ConsoleUtilities.GetIsSchedulingInformationValid())
			{
				return;
			}
			if (contextualFile.CheckOutType != SPFile.SPCheckOutType.None)
			{
				if (!EnsureAllRequiredFieldsPopulated())
				{
					return;
				}
				contextualFile.CheckIn(string.Empty);
				ULS.SendTraceTag(929459512u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Checked in current page: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
			}
			string url = SiteAdminUrls.GetUrl(SiteAdminPages.CheckIn) + "?FileName=" + SPHttpUtility.UrlKeyValueEncode(contextualFile.ServerRelativeUrl) + "&Publish=true&List=" + ConsoleUtilities.ContextualList.ID.ToString() + "&Source=" + SPHttpUtility.UrlKeyValueEncode(ConsoleUtilities.CleanDisplayModeUrl(CommonUtilities.CurrentUri.PathAndQuery));
			ULS.SendTraceTag(930035827u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Current page being published: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
			ConsoleUtilities.CleanRedirect(url);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(929459553u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to publish page: {0}", ex.Message);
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

	/// <summary>Allows the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.PublishWithCommentAction" /> object to specify whether it should be enabled or disabled without being restricted to what is defined in the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> enumeration.</summary>
	/// <returns>A Boolean value that represents whether the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.PublishWithCommentAction" /> object should be enabled.The default return value for this method checks the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.RequiredStates" /> property against the current state of the page.</returns>
	/// <param name="currentState">Bitmask of <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> class that represents the current state of the page.</param>
	public override bool IsCurrentlyEnabled(AuthoringStates currentState)
	{
		return PublishAction.PublishActionIsCurrentlyEnabled(Page);
	}
}
