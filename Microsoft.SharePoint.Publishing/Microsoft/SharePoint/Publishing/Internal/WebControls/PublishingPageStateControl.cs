using System;
using System.Collections;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public sealed class PublishingPageStateControl : SPPageStateControl
{
	private const string PageIsPublishingPageStateName = "ItemIsPublishingPage";

	private const string PageIsExpiredStateName = "ItemIsExpired";

	private const string WebIsPublishingSiteStateName = "WebIsPublishingSite";

	private const string UserHasViewVersionsRightsStateName = "UserHasViewVersionsRights";

	private const string UserHasEnumeratePermissionsRightsStateName = "UserHasEnumeratePermissionsRights";

	private const string PageIsAwaitingApprovalFromCurrentUserStateName = "ItemIsAwaitingApprovalFromCurrentUser";

	private const string ItemIsLockedStateName = "ItemIsLocked";

	private const string IndicatorTitleResourceFile = "cms";

	private const string DismissErrorDialogJavascript = "SP.Ribbon.PageState.PageStateHandler.dismissErrorDialog();";

	private static StateFlagToStateStringEntry[] statesToStringArray = new StateFlagToStateStringEntry[29]
	{
		new StateFlagToStateStringEntry(AuthoringStates.IsPublishingPageTrue, "ItemIsPublishingPage"),
		new StateFlagToStateStringEntry(AuthoringStates.PageIsExpiredTrue, "ItemIsExpired"),
		new StateFlagToStateStringEntry(AuthoringStates.CheckedInVersionExistsTrue, "ItemHasCheckedInVersion"),
		new StateFlagToStateStringEntry(AuthoringStates.IsMasterPageGalleryFileTrue, "ItemIsMasterPageGalleryFile"),
		new StateFlagToStateStringEntry(AuthoringStates.InEditModeTrue, "ViewModeIsEdit"),
		new StateFlagToStateStringEntry(AuthoringStates.IsDocLibListItemTrue, "ItemIsInLibrary"),
		new StateFlagToStateStringEntry(AuthoringStates.IsCheckedOutToCurrentUserTrue, "ItemIsCheckedOutToCurrentUser"),
		new StateFlagToStateStringEntry(AuthoringStates.IsCheckedOutToOtherUserTrue, "ItemIsCheckedOutToOtherUser"),
		new StateFlagToStateStringEntry(AuthoringStates.IsPublishingSiteTrue, "WebIsPublishingSite"),
		new StateFlagToStateStringEntry(AuthoringStates.InSharedView, "ItemIsInSharedView"),
		new StateFlagToStateStringEntry(AuthoringStates.InPersonalView, "ItemIsInPersonalView"),
		new StateFlagToStateStringEntry(AuthoringStates.IsMajorVersionTrue, "ItemIsMajorVersion"),
		new StateFlagToStateStringEntry(AuthoringStates.IsMinorVersionTrue, "ItemIsMinorVersion"),
		new StateFlagToStateStringEntry(AuthoringStates.IsScheduledStatusTrue, "ItemIsScheduled"),
		new StateFlagToStateStringEntry(AuthoringStates.IsPendingApprovalTrue, "ItemIsPendingApproval"),
		new StateFlagToStateStringEntry(AuthoringStates.PageHasCustomizableZonesTrue, "ItemHasCustomizableZones"),
		new StateFlagToStateStringEntry(AuthoringStates.PageHasPersonalizableZonesTrue, "ItemHasPersonalizableZones"),
		new StateFlagToStateStringEntry(AuthoringStates.IsApprovalWorkflowCancelEnabledTrue, "ItemCancelWorkflowEnabled"),
		new StateFlagToStateStringEntry(AuthoringStates.IsItemWaitingForApprovalTrue, "ItemIsPendingApproval"),
		new StateFlagToStateStringEntry(AuthoringStates.IsDefaultPageTrue, "ItemIsDefaultPage"),
		new StateFlagToStateStringEntry(AuthoringStates.SaveConflictExistsTrue, "ViewModeHasSaveConflict"),
		new StateFlagToStateStringEntry(AuthoringStates.InWebPartDesignModeTrue, "ViewModeIsWebPartDesign"),
		new StateFlagToStateStringEntry(AuthoringStates.MinorVersionsEnabledTrue, "DocLibMinorVersionsEnabled"),
		new StateFlagToStateStringEntry(AuthoringStates.CheckOutRequiredTrue, "DocLibCheckoutRequired"),
		new StateFlagToStateStringEntry(AuthoringStates.ContentApprovalEnabledTrue, "DocLibApprovalEnabled"),
		new StateFlagToStateStringEntry(AuthoringStates.IsFormPageTrue, "ItemIsFormsPage"),
		new StateFlagToStateStringEntry(AuthoringStates.PageHasFieldControlsTrue, "ItemHasFieldControls"),
		new StateFlagToStateStringEntry(AuthoringStates.IsApprovalWorkflowTaskActiveForUserTrue, "ItemIsAwaitingApprovalFromCurrentUser"),
		new StateFlagToStateStringEntry(AuthoringStates.IsApprovalWorkflowConfiguredTrue, "DocLibWorkflowEnabled")
	};

	public override string CurrentItemVersion => ConsoleContext.CurrentItemVersion;

	public override string CurrentItemCheckoutOwner => ConsoleContext.CurrentItemCheckoutOwnerId;

	internal bool CheckMissingRequiredFields()
	{
		bool result = false;
		string editPropertiesURLIfAnyMissingRequiredFields = SPPageStateControl.GetEditPropertiesURLIfAnyMissingRequiredFields(isUpload: false);
		if (editPropertiesURLIfAnyMissingRequiredFields != null)
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("SP.Utilities.HttpUtility.navigateTo('");
			stringBuilder.Append(HttpEncodingUtility.UrlPathEncode(editPropertiesURLIfAnyMissingRequiredFields));
			stringBuilder.Append("');");
			SetErrorCondition(Resources.GetString("MissingRequiredFieldsErrorMessage"), 2u, new string[2]
			{
				SPResource.GetString(CultureInfo.CurrentCulture, "PageStateOkButton"),
				SPResource.GetString(CultureInfo.CurrentCulture, "ButtonTextCancel")
			}, new string[2]
			{
				stringBuilder.ToString(),
				"SP.Ribbon.PageState.PageStateHandler.dismissErrorDialog();"
			});
			result = true;
		}
		return result;
	}

	internal bool SaveAndRouteIfNecessary(string eventArgument, ref PublishingPage currentPage, bool saveOnly, out bool wasRouted)
	{
		wasRouted = false;
		bool flag = currentPage.RequiresRouting && (!saveOnly || (!SPContext.Current.List.ForceCheckout && currentPage.ListItem.File.CheckOutType == SPFile.SPCheckOutType.None));
		if (!EnsureItemSavedIfEditMode(eventArgument))
		{
			return false;
		}
		if ((!saveOnly || flag) && CheckMissingRequiredFields())
		{
			return false;
		}
		if (!saveOnly && !EnsureSchedulingStateIsValid())
		{
			return false;
		}
		if (flag)
		{
			string url = currentPage.Url;
			string directoryName = Path.GetDirectoryName(url);
			string value = directoryName;
			string checkinComments = GetCheckinComments();
			if (currentPage.RequiresRouting)
			{
				currentPage = PublishingPage.Route(currentPage, checkinComments);
				string url2 = currentPage.Url;
				FriendlyUrlEventReceiver.UpdateTargetUrls(currentPage.PublishingWeb.Web, url, url2);
				value = Path.GetDirectoryName(url2);
			}
			if (!directoryName.Equals(value, StringComparison.OrdinalIgnoreCase))
			{
				wasRouted = true;
			}
		}
		return true;
	}

	internal static string GetRedirectUrlForCurrentPage(PublishingPage currentPage, bool wasRouted)
	{
		string text = string.Empty;
		TaxonomyNavigationContext current = TaxonomyNavigationContext.Current;
		if (current != null && current.HasNavigationContext)
		{
			text = SPContext.Current.Site.MakeFullUrl(current.ResolvedDisplayUrl);
		}
		if (string.IsNullOrEmpty(text))
		{
			text = currentPage.Uri.ToString();
		}
		if (wasRouted)
		{
			text = ConsoleUtilities.AddQueryStringParameterToUrl(text, "route", "1");
		}
		return text;
	}

	internal string GetCheckinComments()
	{
		return Page.Request.Form[SPPageStateControl.InputCommentsClientId];
	}

	internal void CheckinPage(PublishingPage currentPage)
	{
		if (currentPage.ListItem.File.CheckOutType != SPFile.SPCheckOutType.None)
		{
			currentPage.CheckIn(GetCheckinComments());
			OnPageStateChanged();
			ULS.SendTraceTag(942961764u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Checked in current page: {0}", currentPage.Uri.ToString());
		}
	}

	public override void PopulateStates()
	{
		AuthoringStates authoringStates = ConsoleNode.CurrentState(Page);
		for (int i = 0; i < statesToStringArray.Length; i = checked(i + 1))
		{
			StateFlagToStateStringEntry stateFlagToStateStringEntry = statesToStringArray[i];
			if ((authoringStates & stateFlagToStateStringEntry.stateFlag) != 0)
			{
				currentState[stateFlagToStateStringEntry.stateString] = "1";
			}
		}
		CombinedBasePermissions combinedBasePermissions = ConsoleNode.CurrentPermissions();
		if ((combinedBasePermissions.ListItemPermissions & SPBasePermissions.EditListItems) != 0)
		{
			currentState["UserHasContributorRights"] = "1";
		}
		if ((combinedBasePermissions.ListItemPermissions & SPBasePermissions.CancelCheckout) != 0)
		{
			currentState["UserHasOverrideCheckoutRights"] = "1";
		}
		if ((combinedBasePermissions.ListItemPermissions & SPBasePermissions.ApproveItems) != 0)
		{
			currentState["UserHasApproverRights"] = "1";
		}
		if ((combinedBasePermissions.ListItemPermissions & SPBasePermissions.DeleteListItems) != 0)
		{
			currentState["UserHasDeleteRights"] = "1";
		}
		if ((combinedBasePermissions.SitePermissions & SPBasePermissions.ManageWeb) != 0)
		{
			currentState["UserHasManageWebRights"] = "1";
		}
		SPList contextualList = ConsoleUtilities.ContextualList;
		if (contextualList != null && contextualList.EnableVersioning)
		{
			currentState["DocLibVersioningEnabled"] = "1";
		}
		if ((combinedBasePermissions.ListItemPermissions & SPBasePermissions.ViewVersions) != 0)
		{
			currentState["UserHasViewVersionsRights"] = "1";
		}
		if ((combinedBasePermissions.ListItemPermissions & SPBasePermissions.EnumeratePermissions) != 0)
		{
			currentState["UserHasEnumeratePermissionsRights"] = "1";
		}
		if (ConsoleUtilities.CheckPermissions(SPBasePermissions.EditListItems))
		{
			ICachedPage cachedPage = ConsoleUtilities.ContextualListItemCached as ICachedPage;
			if (cachedPage != null && cachedPage.CheckedOutByUserId == 1073741823)
			{
				currentState["ItemIsCheckedOutToSystemUser"] = "1";
			}
			if (cachedPage != null && cachedPage.IsLocked)
			{
				currentState["ItemIsLocked"] = "1";
			}
		}
	}

	public override void OnPageStateChanged()
	{
		ConsoleNode.ClearCachedState();
		CachedObjectFactoryUtils.FlushCurrentItemCachedState();
	}

	public override void PopulateStatusMessages()
	{
		if (currentState["ItemIsFormsPage"] != null)
		{
			return;
		}
		DictionaryEntry dictionaryEntry = default(DictionaryEntry);
		string customStatusKey = null;
		dictionaryEntry.Value = PublishingPageStatusIndicator.RenderStatusString(Page, string.Empty, ID, out customStatusKey);
		if (!string.IsNullOrEmpty(customStatusKey) && SPUtility.ContextCompatibilityLevel >= 15)
		{
			dictionaryEntry.Key = customStatusKey;
		}
		else if (SPUtility.ContextCompatibilityLevel < 15)
		{
			dictionaryEntry.Key = HttpContext.GetGlobalResourceObject("cms", "statusindicator_status_label", CultureInfo.CurrentUICulture).ToString() + ":";
		}
		else
		{
			dictionaryEntry.Key = HttpContext.GetGlobalResourceObject("cms", "statusindicator_status_label15", CultureInfo.CurrentUICulture).ToString();
		}
		statusMessages.Add(dictionaryEntry);
		SPList contextualList = ConsoleUtilities.ContextualList;
		if (contextualList == null)
		{
			return;
		}
		ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
		if (contextualListItemCached == null)
		{
			return;
		}
		ICachedPage cachedPage = contextualListItemCached as ICachedPage;
		if (ScheduledItem.GetIsSchedulingEnabledOnList(contextualList) && !PublishingPageStatusIndicator.IsLockedAsSystem(contextualListItemCached))
		{
			DictionaryEntry dictionaryEntry2 = new DictionaryEntry
			{
				Key = HttpContext.GetGlobalResourceObject("cms", "statusindicator_publicationstartdate_label", CultureInfo.CurrentUICulture).ToString() + ":"
			};
			StringBuilder stringBuilder = new StringBuilder();
			string valueToEncode = EditPropertiesAction.EditPageUrl(Page, contextualListItemCached);
			bool flag = ConsoleUtilities.ContextualPersonalizationScope(Page) == PersonalizationScope.Shared;
			bool flag2 = ConsoleUtilities.IsCheckedOutByOtherUser(contextualListItemCached);
			bool flag3 = flag && flag2;
			if (flag3)
			{
				stringBuilder.Append("<a id=\"" + HttpEncodingUtility.HtmlAttributeEncode(ID + "_anchor") + "\" href=\"" + SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.NoEncode(valueToEncode)) + "\" title=\"");
				stringBuilder.Append(SPHttpUtility.HtmlEncode(Resources.GetFormattedString("ConsoleEditPublicationScheduleTooltip")));
				stringBuilder.Append("\">");
			}
			if (cachedPage != null)
			{
				stringBuilder.Append(ConsoleUtilities.GetPageStartPublishDateText(cachedPage));
			}
			else
			{
				stringBuilder.Append(SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(Resources.GetFormattedString("PageDetailsNoPublishDate")));
			}
			if (flag3)
			{
				stringBuilder.Append("</a>");
			}
			dictionaryEntry2.Value = stringBuilder.ToString();
			statusMessages.Add(dictionaryEntry2);
		}
		if (cachedPage == null)
		{
			return;
		}
		if (HttpContext.Current != null)
		{
			string text = HttpContext.Current.Request.QueryString.Get("route");
			if (text == "1")
			{
				DictionaryEntry dictionaryEntry3 = new DictionaryEntry
				{
					Key = Resources.GetString("PageRoutedInformationTitle"),
					Value = Resources.GetString("PageRoutedInformationValue")
				};
				statusMessages.Add(dictionaryEntry3);
			}
		}
		if (!cachedPage.IsOnHold && !cachedPage.IsRecord && currentState["ItemIsCheckedOutToOtherUser"] != null)
		{
			DictionaryEntry dictionaryEntry4 = new DictionaryEntry
			{
				Value = ConsoleUtilities.GetPageCheckedOutMessage(ConsoleUtilities.ContextualFile),
				Key = Resources.GetString("PageCheckoutInformationTitle")
			};
			statusMessages.Add(dictionaryEntry4);
		}
		if (ConsoleUtilities.IsNewVariationSourceAvailable(cachedPage))
		{
			currentState["ForceShowStatus"] = "1";
			DictionaryEntry dictionaryEntry5 = new DictionaryEntry
			{
				Key = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(Resources.GetString("VariationUpdateInformationTitle"))
			};
			string empty = string.Empty;
			empty = string.Format(CultureInfo.CurrentCulture, SPHttpUtility.HtmlEncode(Resources.GetString("VariationUpdateInformationValue")), new object[2] { "<a href=\"javascript:Pub.Ribbon.PubCommands.variationsViewChanges();\" style=\"text-decoration: underline\">", "</a>" });
			dictionaryEntry5.Value = empty;
			statusMessages.Add(dictionaryEntry5);
		}
		if (ConsoleUtilities.IsVariationTargetPageAvailableToBeCreated(cachedPage))
		{
			DictionaryEntry dictionaryEntry6 = new DictionaryEntry
			{
				Key = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(Resources.GetString("VariationsTargetsNotCreatedTitle"))
			};
			string empty2 = string.Empty;
			empty2 = ((!ConsoleUtilities.IsCheckedOutToCurrentUser() && !ConsoleUtilities.IsCheckedOutByOtherUser()) ? string.Format(CultureInfo.CurrentCulture, SPHttpUtility.HtmlEncode(Resources.GetString("VariationsTargetsNotCreatedPageCheckedIn")), new object[2] { "<a href=\"javascript:Pub.Ribbon.PubCommands.variationsCreate();\" style=\"text-decoration: underline\">", "</a>" }) : string.Format(CultureInfo.CurrentCulture, SPHttpUtility.HtmlEncode(Resources.GetString("VariationsTargetsNotCreatedPageCheckedOut"))));
			dictionaryEntry6.Value = empty2;
			statusMessages.Add(dictionaryEntry6);
		}
	}

	internal bool EnsureSchedulingStateIsValid()
	{
		string isSchedulingStateValidMessage = ConsoleUtilities.GetIsSchedulingStateValidMessage();
		bool result = true;
		if (!string.IsNullOrEmpty(isSchedulingStateValidMessage))
		{
			SetErrorCondition(isSchedulingStateValidMessage, 1u, new string[1] { SPResource.GetString(CultureInfo.CurrentCulture, "PageStateOkButton") }, new string[1] { "SP.Ribbon.PageState.PageStateHandler.dismissErrorDialog();" });
			result = false;
		}
		return result;
	}

	protected override void PopulateCommandHandlers()
	{
		base.PopulateCommandHandlers();
		commandHandlers[3] = new PublishingPageEditHandler(this);
		commandHandlers[5] = new PublishingPageCheckinHandler(this);
		commandHandlers[9] = new PublishingPageSubmitForApprovalHandler(this);
		commandHandlers[11] = new PublishingPagePublishHandler(this);
		commandHandlers[2] = new PublishingPageSaveAndStopEditHandler(this);
		commandHandlers[4] = new PublishingPageDontSaveAndStopEditHandler(this);
		commandHandlers[0] = new PublishingPageSaveHandler(this);
		commandHandlers[13] = new PublishingPageApproveHandler(this);
		commandHandlers[16] = new PublishingPageUpdatePageStateHandler(this);
		commandHandlers[12] = new PublishingPageUnpublishHandler(this);
		commandHandlers[6] = new PublishingPageCheckoutHandler(this);
		commandHandlers[7] = new PublishingPageOverrideCheckoutHandler(this);
	}

	internal SPRibbonCommandHandler GetCommandHandler(TransitionCommandHandler handlerType)
	{
		return commandHandlers[(int)handlerType];
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public static PublishingPageStateControl GetCurrentPublishingPageStateControl(Page page)
	{
		if (page == null)
		{
			return null;
		}
		return page.Items[typeof(PublishingPageStateControl)] as PublishingPageStateControl;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		Page.Items[typeof(PublishingPageStateControl)] = this;
		base.RibbonTrimmer = new PublishingRibbonTrimmer(Page, SPRibbon.GetCurrent(Page));
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		if (!Visible)
		{
			return;
		}
		if (!Page.IsPostBack)
		{
			string text = HttpContext.Current.Request.QueryString.Get("AuthoringError");
			if (!string.IsNullOrEmpty(text) && string.CompareOrdinal(text, "EditModeLockedByWorkflow") == 0)
			{
				StringBuilder stringBuilder = new StringBuilder();
				stringBuilder.Append(ConsoleUtilities.SetFormFieldInJavascript(Page.Form.Name, "MSOAC_EditDuringWorkflow", "1"));
				stringBuilder.Append(commandHandlers[3].HandlerCommand);
				StringBuilder stringBuilder2 = new StringBuilder();
				stringBuilder2.Append("SP.Utilities.HttpUtility.navigateTo('");
				stringBuilder2.Append(ConsoleUtilities.RemoveAuthoringErrors(base.ContextUri));
				stringBuilder2.Append("');");
				SetErrorCondition(Resources.GetString("PageStateLockedByWorkflowErrorMessage"), 2u, new string[2]
				{
					SPResource.GetString(CultureInfo.CurrentCulture, "PageStateOkButton"),
					SPResource.GetString(CultureInfo.CurrentCulture, "ButtonTextCancel")
				}, new string[2]
				{
					stringBuilder.ToString(),
					stringBuilder2.ToString()
				});
			}
		}
		base.OnPreRender(e);
		if (SPContext.Current != null && SPContext.Current.Site != null && !SPContext.Current.Site.IsSmallBusinessWebsite())
		{
			AuthoringStatesEx authoringStatesEx = ConsoleNode.CurrentStateEx();
			if ((authoringStatesEx & AuthoringStatesEx.ManagedNavigationEnabledTrue) != 0)
			{
				FriendlyUrlUtilities.AddFriendlyUrlPageContextInfo(Page);
				FriendlyUrlUtilities.AddFriendlyUrlPageStatusScript(Page);
			}
		}
		DetermineInitialTab();
	}

	private void DetermineInitialTab()
	{
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (current != null && current.InitialTabId == "Ribbon.WebPartPage")
		{
			current.SetInitialTabId("Ribbon.WikiPageTab", "WSSPageStateVisibilityContext");
			current.Minimized = false;
			current.ServerRendered = false;
		}
	}

	protected override void RefreshAuthoredItemVersion()
	{
		base.RefreshAuthoredItemVersion();
		if (ConsoleUtilities.ContextualListItemCached != null)
		{
			ConsoleContext.AuthoringItemVersion = ConsoleUtilities.GetListItemVersion(ConsoleUtilities.ContextualListItemCached);
		}
	}

	public static string PrependNotificationCode(string strJSCode, string notificationResource)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("SP.SOD.executeFunc('sp.ui.pub.ribbon.js', 'Pub.Ribbon.PubCommands', function() {");
		stringBuilder.Append("Pub.Ribbon.PubCommands.notifyProgress(");
		stringBuilder.Append(notificationResource);
		stringBuilder.Append(");");
		stringBuilder.Append(strJSCode);
		stringBuilder.Append("});");
		return stringBuilder.ToString();
	}
}
