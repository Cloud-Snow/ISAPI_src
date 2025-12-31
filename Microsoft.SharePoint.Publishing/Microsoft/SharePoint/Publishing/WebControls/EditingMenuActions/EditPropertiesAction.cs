using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides methods and properties required by the Editing Menu Actions console action available to the Editing Menu.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class EditPropertiesAction : ConsoleAction
{
	[DataContract]
	internal class JsonEditProperties
	{
		[DataMember]
		internal string editPropertiesFn;
	}

	private const string EditPagePropertiesPostBackEventArgument = "editPageProperties";

	/// <summary>Gets the states required to enable this action.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.IsPublishingPageTrue | AuthoringStates.IsCheckedOutToOtherUserFalse | AuthoringStates.InSharedView | AuthoringStates.SaveConflictExistsFalse;

	/// <summary>Gets the SPBasePermissions enumeration required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EditListItems;

	/// <summary>Gets or sets the URL to navigate to for this action.</summary>
	public override string NavigateUrl
	{
		get
		{
			if (ConsoleUtilities.FormContextMode == SPControlMode.Edit && !ConsoleUtilities.IsCheckedOutToCurrentUser(ConsoleUtilities.ContextualFile))
			{
				return GetConfirmJSWithPageHead("EditPropertiesPageNotCheckedOutSaveWarning", "editPageProperties");
			}
			return "javascript:" + Page.ClientScript.GetPostBackEventReference(this, "editPageProperties");
		}
	}

	/// <summary>Gets the display name for this action.</summary>
	public override string DisplayText
	{
		get
		{
			SPList contextualList = ConsoleUtilities.ContextualList;
			if (contextualList == null || !ScheduledItem.GetIsSchedulingEnabledOnList(contextualList))
			{
				return string.Format(CultureInfo.CurrentUICulture, Resources.GetString("ConsolePageSettingsSchedulingDisabled"));
			}
			return string.Format(CultureInfo.CurrentUICulture, Resources.GetString("ConsolePageSettingsSchedulingEnabled"));
		}
	}

	/// <summary>Initializes this specific console action. </summary>
	public EditPropertiesAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("EditProperties"));
	}

	public override string[] GetRibbonTabIdsWhereConsoleActionIsShown()
	{
		return new string[1] { "Ribbon.EditingTools.CPEditTab" };
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to pass to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		try
		{
			if (EnsureItemSavedIfEditMode(forceSave: false, eventArgument, "editPageProperties"))
			{
				ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
				if (contextualListItemCached == null)
				{
					ULS.SendTraceTag(929459304u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Couldn't edit properties of current page: {0}, because list item was null", CommonUtilities.CurrentUri.AbsoluteUri);
					throw new SPException();
				}
				string url = EditPageUrl(Page, contextualListItemCached);
				ULS.SendTraceTag(929459305u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Console: Current page whose properties are being edited: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
				ConsoleUtilities.CleanRedirect(url);
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(929459306u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to edit properties for page: {0}", ex.Message);
			ConsoleNode consoleNode = new ConsoleNode();
			ConsoleNode consoleNode2 = new ConsoleNode(consoleNode);
			consoleNode2.Action = new ExitWithoutSavingAction();
			consoleNode2.Action.ID = "editPagePropertiesErrorActionExitNoSave";
			consoleNode.ChildConsoleNodes.Add(consoleNode2);
			ShowError(ex, new ConsoleError(ex.Message, consoleNode));
		}
		finally
		{
			CachedObjectFactoryUtils.FlushCurrentItemCachedState();
		}
	}

	public override void RegisterClientData()
	{
		RegisterDefaultScript();
		JsonEditProperties jsonEditProperties = new JsonEditProperties();
		jsonEditProperties.editPropertiesFn = Page.ClientScript.GetPostBackEventReference(this, "editPageProperties");
		jsonEditProperties.OutputJson(Page, "editProperties");
	}

	protected override bool ShouldRenderWithoutTabs()
	{
		bool result = false;
		if (SPUtility.ContextCompatibilityLevel < 15)
		{
			result = base.ShouldRenderWithoutTabs();
		}
		else if (ConsoleUtilities.CheckPermissions(UserRights) && ConsoleUtilities.ContextualListItemCached != null && ConsoleUtilities.ContextualListItemCached.ModerationStatusHasValue)
		{
			result = ConsoleUtilities.ContextualListItemCached.ModerationStatus == SPModerationStatusType.Scheduled;
		}
		return result;
	}

	internal static string EditPageUrl(Page page, ICachedListItem myListItem)
	{
		string text = CommonUtilities.CurrentUri.PathAndQuery;
		if (ConsoleUtilities.GetContextualControlMode(page) == SPControlMode.Edit)
		{
			text = ConsoleUtilities.AddQueryStringParameterToUrl(text, "DisplayMode", "Design");
		}
		if (ConsoleUtilities.FormContextMode == SPControlMode.Edit)
		{
			text = ConsoleUtilities.AddQueryStringParameterToUrl(text, "ControlMode", "Edit");
		}
		return SiteAdminUrls.GetUrl(SiteAdminPages.PageSettings) + "?Source=" + SPHttpUtility.UrlKeyValueEncode(text) + "&CancelSource=" + SPHttpUtility.UrlKeyValueEncode(text) + "&Page=" + SPHttpUtility.UrlKeyValueEncode(myListItem.ListItemId.ToString(CultureInfo.InvariantCulture));
	}
}
