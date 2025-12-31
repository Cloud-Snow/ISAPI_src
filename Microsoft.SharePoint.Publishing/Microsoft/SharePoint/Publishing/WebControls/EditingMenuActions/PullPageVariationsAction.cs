using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Internal.CodeBehind;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class PullPageVariationsAction : ConsoleAction, ICallbackEventHandler
{
	[DataContract]
	internal class JsonPullPageVariation
	{
		[DataMember]
		internal string url;
	}

	private const string PullPagePostBackEventArgument = "pullVariationsSourcePage";

	public override AuthoringStates RequiredStates => AuthoringStates.CheckedOutVersionExistsFalse | AuthoringStates.InEditModeFalse | AuthoringStates.IsPublishingSiteTrue | AuthoringStates.CheckedInVersionExistsTrue;

	public override SPBasePermissions UserRights => SPBasePermissions.AddListItems;

	public override string NavigateUrl => "javascript:" + PullPagePostBack();

	public PullPageVariationsAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("PullPage"));
	}

	private static bool enqueuePullPageVariationsJob(string webUrl, string sourcePageUrl, SPListItem currentItem)
	{
		int itemID = 0;
		SPUser currentUser = currentItem.Web.CurrentUser;
		bool success = false;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(webUrl);
			using SPWeb sPWeb = sPSite.OpenWeb();
			string strUrl = CommonUtilities.ConcatUrls(sPWeb.Url, currentItem.Url);
			SPListItem listItem = sPWeb.GetListItem(strUrl);
			PublishingPage publishingPage = PublishingPage.GetPublishingPage(listItem);
			ReadOnlyCollection<VariationLabel> labels = new ReadOnlyCollection<VariationLabel>(new List<VariationLabel> { publishingPage.Label });
			PublishingPage sourceVariation = publishingPage.GetSourceVariation();
			SPWeb sPWeb2 = null;
			if (sourceVariation != null)
			{
				sPWeb2 = sourceVariation.ListItem.Web;
			}
			if (sourceVariation != null && sourceVariation.ListItem.DoesUserHavePermissions(currentUser, SPBasePermissions.ViewListItems))
			{
				itemID = sourceVariation.ListItem.ID;
				VariationWorkItemHelper.EnqueuePropagatePageWorkItem(sPWeb2.Site, sPWeb2, sourceVariation.ListItem.ID, VariationJobType.SyncPagePullPage, DateTime.UtcNow, labels);
				CachedVariationSettings cachedVariationSettings = CachedVariationSettings.CreateVariationSettings(sPSite);
				using (new ThreadCultureScope(cachedVariationSettings.RootWebLocale, cachedVariationSettings.RootWebUICulture))
				{
					IVariationsLog variationsLog = VariationsLogFactory.CreateLogger(Resources.GetString("VariationsSpawnPagesBackgroundJobTitle"), LongRunningOperationJob.OperationType.VariationPagePropagation, sPWeb);
					variationsLog.AddSuccess(Resources.GetFormattedString("PullPageJobSubmitted", sourcePageUrl));
					variationsLog.CloseSiteAndWeb();
				}
				success = true;
			}
		});
		return success;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!SPUtility.ValidateFormDigest() || !Page.IsPostBack)
		{
			throw new SecurityException(Resources.GetString("ErrorSecurityValidationFailed"));
		}
		if (!(eventArgument == "pullVariationsSourcePage"))
		{
			return;
		}
		try
		{
			SPListItem contextualListItem = ConsoleUtilities.ContextualListItem;
			string url = contextualListItem.Web.Url;
			string empty = string.Empty;
			string text = string.Empty;
			string keyOrValueToEncode = string.Empty;
			using (SPSite sPSite = new SPSite(url))
			{
				using SPWeb sPWeb = sPSite.OpenWeb();
				string strUrl = CommonUtilities.ConcatUrls(sPWeb.Url, contextualListItem.Url);
				SPListItem listItem = sPWeb.GetListItem(strUrl);
				PublishingPage publishingPage = PublishingPage.GetPublishingPage(listItem);
				PublishingWeb publishingWeb = publishingPage.PublishingWeb;
				empty = publishingPage.Url;
				text = CommonUtilities.ConcatUrls(url, empty);
				keyOrValueToEncode = CommonUtilities.ConcatUrls(publishingWeb.Web.ServerRelativeUrl, empty);
			}
			if (enqueuePullPageVariationsJob(url, text, contextualListItem))
			{
				string secondPart = string.Format(CultureInfo.InvariantCulture, SubmitVariationsPage.submitVariationsPageUrl, new object[3]
				{
					SPHttpUtility.UrlKeyValueEncode(keyOrValueToEncode),
					SPHttpUtility.UrlKeyValueEncode(SubmitVariationsPage.submitVariationTypeUpdatePage),
					SPHttpUtility.UrlKeyValueEncode(text)
				});
				secondPart = CommonUtilities.ConcatUrls(SPUtility.GetWebLayoutsFolder(contextualListItem.Web), secondPart);
				SPUtility.Redirect(secondPart, SPRedirectFlags.Default, Context);
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(129168u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "Console: Failed to Pull Page from the Source of Variation", ex.Message);
			ConsoleNode consoleNode = new ConsoleNode();
			ConsoleNode consoleNode2 = new ConsoleNode(consoleNode);
			consoleNode2.Action = new ExitWithoutSavingAction();
			consoleNode2.Action.ID = "declinePageErrorActionExitNoSave";
			consoleNode.ChildConsoleNodes.Add(consoleNode2);
			ShowError(ex, new ConsoleError(ex.Message, consoleNode));
		}
		finally
		{
			CachedObjectFactoryUtils.FlushCurrentItemCachedState();
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void RaiseCallbackEvent(string eventArgument)
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public string GetCallbackResult()
	{
		if (!SPUtility.ValidateFormDigest() || !Page.IsPostBack)
		{
			throw new SecurityException(Resources.GetString("ErrorSecurityValidationFailed"));
		}
		bool flag = false;
		try
		{
			SPListItem contextualListItem = ConsoleUtilities.ContextualListItem;
			string url = contextualListItem.Web.Url;
			string empty = string.Empty;
			string sourcePageUrl = string.Empty;
			using (SPSite sPSite = new SPSite(url))
			{
				using SPWeb sPWeb = sPSite.OpenWeb();
				string strUrl = CommonUtilities.ConcatUrls(sPWeb.Url, contextualListItem.Url);
				SPListItem listItem = sPWeb.GetListItem(strUrl);
				PublishingPage publishingPage = PublishingPage.GetPublishingPage(listItem);
				empty = publishingPage.Url;
				sourcePageUrl = CommonUtilities.ConcatUrls(url, empty);
			}
			if (enqueuePullPageVariationsJob(url, sourcePageUrl, contextualListItem))
			{
				return string.Format(CultureInfo.CurrentCulture, Resources.GetString("VariationsPullPageSuccessfullyEnqueued"));
			}
			return string.Format(CultureInfo.CurrentCulture, Resources.GetString("VariationsPullPageSourcePageDeleted"));
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(1855586u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to Update Page Variation", ex.Message);
			return string.Format(CultureInfo.CurrentCulture, Resources.GetString("VariationsPullPageFailed"));
		}
		finally
		{
			CachedObjectFactoryUtils.FlushCurrentItemCachedState();
		}
	}

	public override bool IsCurrentlyEnabled(AuthoringStates currentState)
	{
		if (!ConsoleUtilities.CheckPermissions(SPBasePermissions.EditListItems))
		{
			return false;
		}
		ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
		if (contextualListItemCached == null)
		{
			return false;
		}
		try
		{
			if (contextualListItemCached is ICachedPage { IsMarkedAsInVariationSourceHierarchy: not false })
			{
				return false;
			}
		}
		catch (ArgumentException)
		{
			return false;
		}
		catch (SPException)
		{
			return false;
		}
		AuthoringStates currentState2 = ConsoleNode.CurrentState(Page);
		return ConsoleNode.IsValidStateForNode(RequiredStates, currentState2);
	}

	internal string PullPagePostBack()
	{
		return Page.ClientScript.GetPostBackEventReference(this, "pullVariationsSourcePage");
	}

	internal string PullPageCallback()
	{
		return Page.ClientScript.GetCallbackEventReference(this, "''", "Pub.Ribbon.PubCommands.pullPageCallbackComplete", string.Empty);
	}

	public override string[] GetRibbonTabIdsWhereConsoleActionIsShown()
	{
		return new string[1] { "Ribbon.WikiPageTab" };
	}

	public override void RegisterClientData()
	{
		JsonPullPageVariation jsonPullPageVariation = new JsonPullPageVariation();
		if (ConsoleUtilities.ContextualSite.CompatibilityLevel < 15)
		{
			jsonPullPageVariation.url = PullPagePostBack();
		}
		else
		{
			jsonPullPageVariation.url = PullPageCallback();
		}
		jsonPullPageVariation.OutputJson(Page, "pullPageVariation");
	}
}
