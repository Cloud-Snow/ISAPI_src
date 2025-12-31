using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public sealed class PublishingPageEditHandler : EditCommandHandler
{
	private const string EditSingleInstancePostBackEventArgument = "editSingleInstance";

	public override string HandlerCommand => GenerateHandlingCommand(forceSwitchToEditMode: false);

	public override string IsEnabledHandler
	{
		get
		{
			if (SPContext.Current.File != null && SPContext.Current.File.Name.Equals(SmallBusinessWebsiteFeature.SearchResultsPagePhysicalUrl, StringComparison.Ordinal) && SPContext.Current.Site.IsSmallBusinessWebsite())
			{
				return string.Empty;
			}
			return base.IsEnabledHandler;
		}
	}

	public PublishingPageEditHandler(SPPageStateControl psc)
		: base(psc)
	{
	}

	private static void EditSingleInstance()
	{
		TaxonomyNavigationContext current = TaxonomyNavigationContext.Current;
		if (current == null || current.FriendlyUrlTerm == null)
		{
			return;
		}
		TaxonomySession taxonomySession = TaxonomyNavigation.CreateTaxonomySessionForEdit(ConsoleUtilities.ContextualWeb);
		using (TaxonomyNavigation.BeginElevationIfAuthorized(taxonomySession))
		{
			NavigationTerm asEditable = current.FriendlyUrlTerm.GetAsEditable(taxonomySession);
			PublishingPage sharedPageForTerm = FriendlyUrlUtilities.GetSharedPageForTerm(asEditable, ConsoleUtilities.ContextualWeb);
			if (sharedPageForTerm == null)
			{
				return;
			}
			PublishingPage publishingPage = FriendlyUrlUtilities.CreateNewFriendlyUrlPage(sharedPageForTerm, asEditable, doChangeChildren: false, doChangeSiblings: false, isCatalog: false);
			if (publishingPage != null)
			{
				SPFile file = publishingPage.ListItem.File;
				if (file.RequiresCheckout && file.CheckOutType == SPFile.SPCheckOutType.None)
				{
					publishingPage.CheckOut();
				}
				string empty = string.Empty;
				empty = ((asEditable.LinkType != NavigationLinkType.FriendlyUrl) ? publishingPage.ListItem.File.ServerRelativeUrl : FriendlyUrlUtilities.GetServerRelativeFriendlyUrl(asEditable));
				SPUtility.Redirect(ConsoleUtilities.DesignModeUrl(empty), SPRedirectFlags.Default, HttpContext.Current);
			}
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (eventArgument == "editSingleInstance")
		{
			EditSingleInstance();
		}
		else if (ConsoleUtilities.AllowEditingDuringRunningWorkflow())
		{
			WorkflowUtilities.CancelApprovalWorkflowsOnCurrentItem();
			SPList contextualList = ConsoleUtilities.ContextualList;
			if (contextualList != null && contextualList.ForceCheckout)
			{
				SPFile contextualFile = ConsoleUtilities.ContextualFile;
				if (contextualFile != null && WebPartManager.GetCurrentWebPartManager(Page).Personalization.Scope == PersonalizationScope.Shared && contextualFile.CheckOutType == SPFile.SPCheckOutType.None)
				{
					contextualFile.CheckOut();
					contextualFile.Update();
				}
			}
			parentStateControl.OnPageStateChanged();
			SPUtility.Redirect(ConsoleUtilities.DesignModeUrl(ConsoleUtilities.RemoveAllQueryStringParameters(CommonUtilities.CurrentUri.OriginalString)), SPRedirectFlags.Default, HttpContext.Current);
		}
		base.RaisePostBackEvent(eventArgument);
	}

	internal string GenerateHandlingCommand(bool forceSwitchToEditMode)
	{
		string text = base.HandlerCommand;
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (current != null && current.CommandUIVisible)
		{
			text = PublishingPageStateControl.PrependNotificationCode(text, "SP.Publishing.Resources.notificationMessageLoading");
		}
		SPContext current2 = SPContext.Current;
		if (current2 != null && !forceSwitchToEditMode && TaxonomyNavigation.DoesTargetUrlHaveMultipleFriendlyUrls(current2.ListItem, includeInheritedSettings: true) && HttpContext.Current.Request.QueryString["ForceEditSwitch"] == null)
		{
			string scriptLiteralToEncode = FriendlyUrlUtilities.GetAdminPageUrlForCurrentTerm(SiteAdminPages.CopySharedPage, includeSourceUrls: true, preserveExistingUrls: false).ToString(HttpUrlEncoding.Uri);
			text = "SP.SOD.executeFunc('sp.ui.dialog.js', 'SP.UI.ModalDialog.showModalDialog', function() {   var dialogOptions=                 {                      showClose: true,                      autoSize: true,                      autoSizeStartWidth: 500,                      url: '" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "',                      dialogReturnValueCallback: function(dlgResult, value){                         if (dlgResult === SP.UI.DialogResult.OK)                         {                             if(value === 'COPY'){" + Page.ClientScript.GetPostBackEventReference(this, "editSingleInstance") + "                             }                             else if(value === 'EDIT'){                                 " + text + "                             }                         }                     }                 };   SP.UI.ModalDialog.showModalDialog(dialogOptions);});";
		}
		if (ConsoleNode.IsValidStateForNode(AuthoringStates.IsScheduledStatusTrue, ConsoleNode.CurrentState(Page)))
		{
			text = "if (confirm('" + SPHttpUtility.EcmaScriptStringLiteralEncode(string.Format(CultureInfo.CurrentCulture, Resources.GetString("OverrideSchedulingOnCheckoutConfirmation"))) + "')) {" + text + "}";
		}
		return text;
	}
}
