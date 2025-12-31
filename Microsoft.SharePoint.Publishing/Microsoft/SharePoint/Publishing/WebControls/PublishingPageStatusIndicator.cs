using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Control that indicates the status of the current page.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PublishingPageStatusIndicator : WebControl
{
	private const string StatusAnchorOnClickFormat = "var mgr = SP.Ribbon.PageManager.get_instance(); if(mgr && (mgr.get_commandDispatcher()).isCommandEnabled('{0}')) (mgr.get_commandDispatcher()).executeCommand('{0}', null); return CancelEvent(event);";

	private const string StatusScheduledAnchorOnClickFormat = "Pub.Ribbon.ManageCommands.editProperties();";

	private const string StatusAnchorOpenMarkup = "<a href=\"javascript:{{}}\" onclick=\"{0}\" style=\"text-decoration: underline\">";

	private const string StatusAnchorCloseTag = "</a>";

	/// <summary>Creates an instance of the PublishingPageStatusIndicator object.</summary>
	public PublishingPageStatusIndicator()
	{
	}

	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter writer)
	{
		writer.Write(RenderStatusString(Page, CssClass, ID, out var _));
	}

	/// <summary>Renders the current status to the web page.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	/// <param name="page">A System.Web.UI.Page object to receive the status message.</param>
	/// <param name="cssClass">A string that contains the name of the CSS object to use when styling the message.</param>
	/// <param name="id">A string that contains the ID of the status message to be rendered.</param>
	public static string RenderStatusString(Page page, string cssClass, string id)
	{
		string customStatusKey = null;
		return RenderStatusString(page, cssClass, id, out customStatusKey);
	}

	internal static string RenderStatusString(Page page, string cssClass, string id, out string customStatusKey)
	{
		StringBuilder stringBuilder = new StringBuilder();
		bool flag = false;
		customStatusKey = null;
		if (SPContext.Current.ListItem == null)
		{
			stringBuilder.Append(SPHttpUtility.HtmlEncode(Resources.GetString("NoPublishingDatesDefined")));
		}
		else
		{
			if (!SPContext.RenderingFromCurrentMetainfo && SPContext.Current.File == null)
			{
				flag = true;
				stringBuilder.Append(ConsoleUtilities.GeneratePageDetailsHyperlinkOpenTag(null, page, cssClass, id));
			}
			AppendTranslationStatus(stringBuilder);
			if (WebPartManager.GetCurrentWebPartManager(page).Personalization.Scope == PersonalizationScope.User)
			{
				stringBuilder.Append(SPHttpUtility.HtmlEncode(Resources.GetString("PageStatusPersonalized")));
			}
			else if (ConsoleUtilities.CheckPermissions(SPBasePermissions.EditListItems) || SPContext.Current.FileLevel == SPFileLevel.Checkout)
			{
				ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
				if (contextualListItemCached != null)
				{
					if (contextualListItemCached.HasFile && IsLockedAsSystem(contextualListItemCached))
					{
						stringBuilder.Append(SPHttpUtility.HtmlEncode(Resources.GetString("PageStatusCheckedOutToSystem")));
					}
					else if (contextualListItemCached.IsPublishingPage)
					{
						if (SPContext.Current.Site.CompatibilityLevel >= 15)
						{
							AppendPublishingStatusString15(stringBuilder, contextualListItemCached, out customStatusKey);
						}
						else
						{
							AppendPublishingStatusString(stringBuilder, contextualListItemCached);
						}
					}
				}
			}
		}
		if (flag)
		{
			stringBuilder.Append(ConsoleUtilities.GeneratePageDetailsHyperlinkCloseTag());
		}
		return stringBuilder.ToString();
	}

	private static void AppendPublishingStatusString(StringBuilder sb, ICachedListItem myListItem)
	{
		if (myListItem.Level == SPFileLevel.Checkout)
		{
			sb.Append(SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentCulture, Resources.GetString("PageStatusBeingEdited"))));
		}
		else if (myListItem.ModerationStatusHasValue)
		{
			SPModerationStatusType moderationStatus = myListItem.ModerationStatus;
			if (WorkflowUtilities.IsDefaultApprovalWorkflowRunning(myListItem) && moderationStatus != SPModerationStatusType.Approved && moderationStatus != SPModerationStatusType.Scheduled)
			{
				sb.Append(SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentCulture, Resources.GetString("PageStatusPending"))));
				return;
			}
			switch (moderationStatus)
			{
			case SPModerationStatusType.Draft:
				sb.Append(SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentCulture, Resources.GetString("PageStatusUnderReview"))));
				break;
			case SPModerationStatusType.Pending:
				sb.Append(SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentCulture, Resources.GetString("PageStatusPending"))));
				break;
			case SPModerationStatusType.Scheduled:
			{
				ICachedPage cachedPage = myListItem as ICachedPage;
				DateTime date = ConsoleUtilities.CorrectDate(cachedPage.StartDate.ToLocalTime());
				sb.Append(SPHttpUtility.HtmlEncode(Resources.GetFormattedString("PageStatusScheduled", SPUtility.FormatDate(ConsoleUtilities.ContextualWeb, date, SPDateFormat.DateTime))));
				ConsoleUtilities.VerifyScheduledState();
				break;
			}
			case SPModerationStatusType.Denied:
				sb.Append(SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentCulture, Resources.GetString("PageStatusDenied"))));
				break;
			case SPModerationStatusType.Approved:
				RenderApprovedPageText(sb);
				break;
			}
		}
		else if (myListItem.Level == SPFileLevel.Draft)
		{
			sb.Append(SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentCulture, Resources.GetString("PageStatusUnderReview"))));
		}
		else
		{
			RenderApprovedPageText(sb);
		}
	}

	private static void ConditionalAppend(StringBuilder sb, string text)
	{
		if (!SPContext.Current.Site.IsSmallBusinessWebsite() || SPContext.Current.Web.AnonymousState != SPWeb.WebAnonymousState.Disabled)
		{
			sb.Append(text);
		}
	}

	private static void AppendPublishingStatusString15(StringBuilder sb, ICachedListItem myListItem, out string customStatusKey)
	{
		customStatusKey = null;
		if (myListItem.HasMajorVersion)
		{
			if (myListItem.Level == SPFileLevel.Checkout)
			{
				ConditionalAppend(sb, GetFormattedStatusMessage("PageStatusPublishedBeingEdited15", "PageStateGroupCheckin"));
				customStatusKey = GetStatusHeader("PageStatusHeaderCheckedOutToCurrentUser");
			}
			else if (myListItem.ModerationStatusHasValue)
			{
				SPModerationStatusType moderationStatus = myListItem.ModerationStatus;
				if (!WorkflowUtilities.IsDefaultApprovalWorkflowRunning(myListItem) || moderationStatus == SPModerationStatusType.Approved || moderationStatus == SPModerationStatusType.Scheduled)
				{
					switch (moderationStatus)
					{
					case SPModerationStatusType.Pending:
						break;
					case SPModerationStatusType.Draft:
					{
						string commandHandler = (WorkflowUtilities.IsDefaultApprovalWorkflowConfigured(myListItem) ? "PageStateGroupSubmitForApproval" : "PageStateGroupPublish");
						ConditionalAppend(sb, GetFormattedStatusMessage("PageStatusPublishedUnderReview15", commandHandler));
						customStatusKey = GetStatusHeader("PageStatusHeaderUnPublishedDraft");
						return;
					}
					case SPModerationStatusType.Scheduled:
					{
						ICachedPage cachedPage = myListItem as ICachedPage;
						DateTime date = ConsoleUtilities.CorrectDate(cachedPage.StartDate.ToLocalTime());
						ConditionalAppend(sb, GetScheduledStatusMessage("PageStatusScheduled15"));
						customStatusKey = GetStatusHeaderWithDate("PageStatusHeaderScheduledOn", date);
						ConsoleUtilities.VerifyScheduledState();
						return;
					}
					case SPModerationStatusType.Denied:
						sb.Append(SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentCulture, Resources.GetString("PageStatusDenied"))));
						return;
					default:
						return;
					}
				}
				ConditionalAppend(sb, GetFormattedStatusMessage("PageStatusPublishedPending15", "PageStateGroupApprove"));
				customStatusKey = GetStatusHeader("PageStatusHeaderWaitingForApproval");
			}
			else if (myListItem.Level == SPFileLevel.Draft)
			{
				string commandHandler2 = (WorkflowUtilities.IsDefaultApprovalWorkflowConfigured(myListItem) ? "PageStateGroupSubmitForApproval" : "PageStateGroupPublish");
				ConditionalAppend(sb, GetFormattedStatusMessage("PageStatusPublishedUnderReview15", commandHandler2));
				customStatusKey = GetStatusHeader("PageStatusHeaderUnPublishedDraft");
			}
		}
		else if (myListItem.Level == SPFileLevel.Checkout)
		{
			ConditionalAppend(sb, GetFormattedStatusMessage("PageStatusBeingEdited15", "PageStateGroupCheckin"));
			customStatusKey = GetStatusHeader("PageStatusHeaderCheckedOutToCurrentUser");
		}
		else if (myListItem.ModerationStatusHasValue)
		{
			SPModerationStatusType moderationStatus2 = myListItem.ModerationStatus;
			if (!WorkflowUtilities.IsDefaultApprovalWorkflowRunning(myListItem) || moderationStatus2 == SPModerationStatusType.Approved || moderationStatus2 == SPModerationStatusType.Scheduled)
			{
				switch (moderationStatus2)
				{
				case SPModerationStatusType.Pending:
					break;
				case SPModerationStatusType.Draft:
				{
					string commandHandler3 = (WorkflowUtilities.IsDefaultApprovalWorkflowConfigured(myListItem) ? "PageStateGroupSubmitForApproval" : "PageStateGroupPublish");
					ConditionalAppend(sb, GetFormattedStatusMessage("PageStatusUnderReview15", commandHandler3));
					customStatusKey = GetStatusHeader("PageStatusHeaderNotPublished");
					return;
				}
				case SPModerationStatusType.Scheduled:
				{
					ICachedPage cachedPage2 = myListItem as ICachedPage;
					DateTime date2 = ConsoleUtilities.CorrectDate(cachedPage2.StartDate.ToLocalTime());
					ConditionalAppend(sb, GetScheduledStatusMessage("PageStatusScheduled15"));
					customStatusKey = GetStatusHeaderWithDate("PageStatusHeaderScheduledOn", date2);
					ConsoleUtilities.VerifyScheduledState();
					return;
				}
				case SPModerationStatusType.Denied:
					sb.Append(SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentCulture, Resources.GetString("PageStatusDenied"))));
					return;
				default:
					return;
				}
			}
			ConditionalAppend(sb, GetFormattedStatusMessage("PageStatusPending15", "PageStateGroupApprove"));
			customStatusKey = GetStatusHeader("PageStatusHeaderWaitingForApproval");
		}
		else if (myListItem.Level == SPFileLevel.Draft)
		{
			ConditionalAppend(sb, GetFormattedStatusMessage("PageStatusUnderReview15", "PageStateGroupPublish"));
			customStatusKey = GetStatusHeader("PageStatusHeaderNotPublished");
		}
	}

	private static string GetFormattedStatusMessage(string resourceId, string commandHandler)
	{
		string text = string.Format(CultureInfo.InvariantCulture, "var mgr = SP.Ribbon.PageManager.get_instance(); if(mgr && (mgr.get_commandDispatcher()).isCommandEnabled('{0}')) (mgr.get_commandDispatcher()).executeCommand('{0}', null); return CancelEvent(event);", new object[1] { commandHandler });
		string text2 = string.Format(CultureInfo.InvariantCulture, "<a href=\"javascript:{{}}\" onclick=\"{0}\" style=\"text-decoration: underline\">", new object[1] { text });
		return string.Format(CultureInfo.CurrentCulture, SPHttpUtility.HtmlEncode(Resources.GetString(resourceId)), new object[2] { text2, "</a>" });
	}

	private static string GetScheduledStatusMessage(string resourceId)
	{
		string text = string.Format(CultureInfo.InvariantCulture, "<a href=\"javascript:{{}}\" onclick=\"{0}\" style=\"text-decoration: underline\">", new object[1] { "Pub.Ribbon.ManageCommands.editProperties();" });
		return string.Format(CultureInfo.CurrentCulture, SPHttpUtility.HtmlEncode(Resources.GetString(resourceId)), new object[2] { text, "</a>" });
	}

	private static string GetStatusHeader(string resourceId)
	{
		return SPHttpUtility.HtmlEncode(Resources.GetString(resourceId));
	}

	private static string GetStatusHeaderWithDate(string resourceId, DateTime date)
	{
		string text = SPUtility.FormatDate(ConsoleUtilities.ContextualWeb, date, SPDateFormat.DateTime);
		return string.Format(CultureInfo.CurrentCulture, SPHttpUtility.HtmlEncode(Resources.GetString(resourceId)), new object[1] { text });
	}

	private static void RenderApprovedPageText(StringBuilder sb)
	{
		sb.Append(SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentUICulture, Resources.GetString("PageStatusLive"))));
	}

	internal static bool IsLockedAsSystem(ICachedListItem item)
	{
		bool result = false;
		if (item.CheckedOutByUserId == 1073741823 && !ConsoleUtilities.IsCheckedOutToCurrentUser(item))
		{
			result = true;
		}
		return result;
	}

	private static void AppendTranslationStatus(StringBuilder sb)
	{
		ICacheManager managerForContextSite = CacheManagerFactory.GetManagerForContextSite();
		SPSite contextualSite = ConsoleUtilities.ContextualSite;
		if (managerForContextSite == null || contextualSite == null || contextualSite.Features[SmsFeatureIds.Translation] == null)
		{
			return;
		}
		try
		{
			ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
			if (contextualListItemCached == null)
			{
				ULS.SendTraceTag(8746315u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "Cached list item is null");
			}
			else
			{
				if (!(contextualListItemCached.GetFieldContents(FieldId.TranslationStatusFieldId, refetchIfFieldNotFound: true) is string text) || !contextualListItemCached.IsPublishingPage)
				{
					return;
				}
				ICachedArea cachedArea = managerForContextSite.ObjectFactory.CreateWebFromWebId(contextualListItemCached.WebId);
				if (cachedArea == null)
				{
					ULS.SendTraceTag(8746316u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "Cached area is null");
					return;
				}
				string localizedString = SPUtility.GetLocalizedString("$Resources:smscore,column_translationstatus_choice_pending;", null, checked((uint)CultureUtility.GetCultureInfo(cachedArea.Locale).LCID));
				if (text == localizedString)
				{
					if (ConsoleUtilities.ContextualList.EnableVersioning)
					{
						sb.Append(SPHttpUtility.HtmlEncode(Resources.GetString("VariationsVersionedPageOutForTranslation")));
					}
					else
					{
						sb.Append(SPHttpUtility.HtmlEncode(Resources.GetString("VariationsUnversionedPageOutForTranslation")));
					}
					sb.Append("<br/>");
				}
			}
		}
		catch (ArgumentException)
		{
		}
	}
}
