using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class EditSeoPropertiesAction : ConsoleAction
{
	[DataContract]
	internal class JsonEditSeoProperties
	{
		[DataMember]
		internal string url;

		[DataMember]
		internal string editSeoPropertiesFn;

		[DataMember]
		internal bool isTermPage;

		[DataMember]
		internal bool isCheckedOut;

		[DataMember]
		internal bool isCheckedOutToCurrentUser;

		[DataMember]
		internal bool forceCheckOut;
	}

	private const string EditPagePropertiesPostBackEventArgument = "editSeoProperties";

	public override AuthoringStates RequiredStates => AuthoringStates.IsPublishingPageTrue | AuthoringStates.IsCheckedOutToOtherUserFalse | AuthoringStates.InSharedView | AuthoringStates.SaveConflictExistsFalse;

	internal override AuthoringStatesEx RequiredStatesEx
	{
		get
		{
			AuthoringStatesEx authoringStatesEx = AuthoringStatesEx.IsCatalogUrlPageFalse;
			if (TaxonomyNavigationContext.Current != null && TaxonomyNavigationContext.Current.HasFriendlyUrl)
			{
				return authoringStatesEx | AuthoringStatesEx.CanUserEditFriendlyUrlTrue;
			}
			return authoringStatesEx | AuthoringStatesEx.PageHasFriendlyUrlFalse;
		}
	}

	public override SPBasePermissions UserRights => SPBasePermissions.EditListItems;

	public override string NavigateUrl
	{
		get
		{
			if (IsTermPage)
			{
				return FriendlyUrlUtilities.GetAdminPageUrlForCurrentTerm(SiteAdminPages.SeoProperties, includeSourceUrls: true, preserveExistingUrls: false).ToString(HttpUrlEncoding.Uri);
			}
			if (ConsoleUtilities.ContextualList.ForceCheckout && ConsoleUtilities.FormContextMode == SPControlMode.Edit && !ConsoleUtilities.IsCheckedOutToCurrentUser(ConsoleUtilities.ContextualFile))
			{
				return GetConfirmJSWithPageHead("EditPropertiesPageNotCheckedOutSaveWarning", "editSeoProperties");
			}
			return "javascript:" + Page.ClientScript.GetPostBackEventReference(this, "editSeoProperties");
		}
	}

	private static bool IsTermPage
	{
		get
		{
			if (TaxonomyNavigationContext.Current != null)
			{
				return TaxonomyNavigationContext.Current.NavigationTerm != null;
			}
			return false;
		}
	}

	public override string[] GetRibbonTabIdsWhereConsoleActionIsShown()
	{
		return new string[1] { "Ribbon.WikiPageTab" };
	}

	internal static string EditPageUrl()
	{
		HttpUrlBuilder adminPageUrlForCurrentTerm = FriendlyUrlUtilities.GetAdminPageUrlForCurrentTerm(SiteAdminPages.SeoProperties, includeSourceUrls: true, preserveExistingUrls: false);
		if (ConsoleUtilities.ContextualListItem != null)
		{
			adminPageUrlForCurrentTerm.Query.AddPair("page", ConsoleUtilities.ContextualListItem.ID.ToString(CultureInfo.InvariantCulture));
		}
		return adminPageUrlForCurrentTerm.ToString(HttpUrlEncoding.Uri);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		try
		{
			if (EnsureItemSavedIfEditMode(forceSave: false, eventArgument, "editSeoProperties"))
			{
				ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
				if (contextualListItemCached == null)
				{
					ULS.SendTraceTag(1642580u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Couldn't edit Seo properties of current page: {0}, because list item was null", CommonUtilities.CurrentUri.AbsoluteUri);
					throw new SPException();
				}
				if (ConsoleUtilities.ContextualList.ForceCheckout && !contextualListItemCached.IsCheckedOut)
				{
					SPListItem contextualListItem = ConsoleUtilities.ContextualListItem;
					PublishingPage publishingPage = PublishingPage.GetPublishingPage(contextualListItem);
					publishingPage.CheckOut();
				}
				string url = EditPageUrl();
				ULS.SendTraceTag(1642581u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Console: Current page whose Seo properties are being edited: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
				ConsoleUtilities.CleanRedirect(url, encodeUrl: false);
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(1642582u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to edit Seo properties for page: {0}", ex.Message);
			ConsoleNode consoleNode = new ConsoleNode();
			ConsoleNode consoleNode2 = new ConsoleNode(consoleNode);
			consoleNode2.Action = new ExitWithoutSavingAction();
			consoleNode2.Action.ID = "editPageSeoPropertiesErrorActionExitNoSave";
			consoleNode.ChildConsoleNodes.Add(consoleNode2);
			ShowError(ex, new ConsoleError(ex.Message, consoleNode));
		}
	}

	public override void RegisterClientData()
	{
		RegisterDefaultScript();
		JsonEditSeoProperties jsonEditSeoProperties = new JsonEditSeoProperties();
		jsonEditSeoProperties.url = NavigateUrl;
		jsonEditSeoProperties.editSeoPropertiesFn = Page.ClientScript.GetPostBackEventReference(this, "editSeoProperties");
		jsonEditSeoProperties.isTermPage = IsTermPage;
		if (!jsonEditSeoProperties.isTermPage)
		{
			ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
			if (contextualListItemCached == null)
			{
				ULS.SendTraceTag(1642583u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Couldn't edit Seo properties of current page: {0}, because list item was null", CommonUtilities.CurrentUri.AbsoluteUri);
				throw new SPException();
			}
			jsonEditSeoProperties.isCheckedOutToCurrentUser = contextualListItemCached.IsCheckedOut && contextualListItemCached.CheckedOutByUserId == SPContext.Current.Web.CurrentUser.ID;
			jsonEditSeoProperties.isCheckedOut = contextualListItemCached.IsCheckedOut;
			jsonEditSeoProperties.forceCheckOut = ConsoleUtilities.ContextualList.ForceCheckout;
		}
		jsonEditSeoProperties.OutputJson(Page, "editSeoProperties");
	}
}
