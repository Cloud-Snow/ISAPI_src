using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Mobile;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

[MdsCompliant(IsCompliant = true)]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public sealed class PublishingRibbon : WebControl
{
	private const string MobileChannelVisibilityContext = "MobileChannelVisibilityContext";

	private const string DeleteConfirmationMessageUpdaterScriptKey = "DeleteConfirmationMessageUpdaterScriptKey";

	private const string DeleteConfirmationMessageUpdaterTemplate = "SP.SOD.executeOrDelayUntilScriptLoaded(function(){{SP.ListOperation.Overrides.overrideDeleteConfirmation('{0}','{1}');}},'SP.Core.js');";

	internal const string variationsPageTabId = "Ribbon.VariationsTab";

	internal const string variationsListTabId = "Ribbon.VariationsListTabGroup.VariationsListTab";

	internal const string variationsDoclibTabId = "Ribbon.VariationsTabGroup.VariationsDoclibTab";

	private static string scriptListEnsuringFunctionRegistrationKey = "scriptListEnsuringFunctionRegistrationKey";

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		ConsoleUtilities.InitializeFormMode(Page);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (SPContext.Current.Web.UIVersion == 3 || current == null)
		{
			return;
		}
		base.OnLoad(e);
		DoDeviceChannelsListDefaultViewRelatedConfiguration(current);
		ICacheManager managerForContextSite = CacheManagerFactory.GetManagerForContextSite();
		ICachedArea cachedArea = managerForContextSite.ObjectFactory.CreateObject(PublishingWeb.GetPublishingWeb(SPContext.Current.Web));
		bool flag = !string.IsNullOrEmpty(cachedArea.VariationGroupId);
		bool isMarkedAsInVariationSourceHierarchy = cachedArea.IsMarkedAsInVariationSourceHierarchy;
		bool isArea = cachedArea.IsArea;
		if (isArea && DeltaPage.IsRenderingDelta(Page))
		{
			Controls.Add(new PageRenderMode
			{
				RenderModeType = PageRenderModeType.Standard
			});
		}
		bool flag2 = false;
		if (!ConsoleVisibleUtilities.ConsoleAppliesInCurrentContext() || (flag2 = ConsoleUtilities.IsFormPage(Page)))
		{
			if (SPContext.Current.Site.CompatibilityLevel > 14 && !ConsoleUtilities.IsDocLibListItem() && !ConsoleUtilities.IsNewListItem())
			{
				LoadListViewRibbon(current, flag, isMarkedAsInVariationSourceHierarchy);
			}
			else if (flag2 && RTEV4Action.IsRteRenderingInEditMode())
			{
				AddRTEControls();
			}
			return;
		}
		bool flag3 = !HttpContext.Current.User.Identity.IsAuthenticated;
		bool flag4 = !ConsoleVisibleUtilities.CanShowSiteActionsMenuItems;
		if (ConsoleVisibleUtilities.InPreviewMode || (isArea && (flag3 || flag4)))
		{
			HideRibbonAndStatusBarAndSiteActionsMenu();
			return;
		}
		if (ConsoleUtilities.ContextualListItemCached != null && ConsoleUtilities.ContextualListItemCached.IsPublishingPage)
		{
			SetRibbonAndStatusBarVisibility(current);
		}
		if (IsRibbonVisible())
		{
			if (flag && !isMarkedAsInVariationSourceHierarchy)
			{
				current.MakeTabAvailable("Ribbon.VariationsTab", "WSSPageStateVisibilityContext");
			}
			TrimUnnecessaryRibbonElements(current);
			Controls.Add(new PageLayoutAction());
			Controls.Add(new SchedulingAction());
			Controls.Add(new CreatePageVariationAction());
			Controls.Add(new UpdateVariationsAction());
			Controls.Add(new PullPageVariationsAction());
			Controls.Add(new ReconcileChangesVariationsAction());
			Controls.Add(new ViewChangesPageVariationAction());
			Controls.Add(new QuickDeployAction());
			Controls.Add(new ShowUnapprovedResourcesAction());
			Controls.Add(new WorkflowStartAction());
			Controls.Add(new WorkflowStatusAction());
			Controls.Add(new WorkflowTasksAction());
			Controls.Add(new PreviewAction());
			Controls.Add(new EditPropertiesAction());
			Controls.Add(new EditSeoPropertiesAction());
			AddRTEControls();
			AddTranslationControls(current, isListView: false);
			ConfigureRibbonForFriendlyUrlPages(current);
		}
	}

	private void LoadListViewRibbon(SPRibbon ribbon, bool inVariationsWeb, bool inVariationsSourceWeb)
	{
		Controls.Add(new ImageRenditionsDocLibAction());
		if (!inVariationsWeb)
		{
			return;
		}
		SPList contextualList = ConsoleUtilities.ContextualList;
		if (contextualList == null)
		{
			return;
		}
		string text = string.Empty;
		if (MultiLingualResourceList.IsValidResourceList(contextualList.BaseType, contextualList.BaseTemplate) && needsVariationsUpdateButtons())
		{
			if (contextualList.BaseType == SPBaseType.DocumentLibrary)
			{
				ribbon.MakeContextualGroupInitiallyVisible("Ribbon.VariationsTabGroup", "WSSGeneral");
				ribbon.MakeTabAvailable("Ribbon.VariationsTabGroup.VariationsDoclibTab", "WSSListAndLibrary");
				text = "Ribbon.VariationsDoclibTab";
			}
			else
			{
				ribbon.MakeContextualGroupInitiallyVisible("Ribbon.VariationsListTabGroup", "WSSGeneral");
				ribbon.MakeTabAvailable("Ribbon.VariationsListTabGroup.VariationsListTab", "WSSListAndLibrary");
				text = "Ribbon.VariationsListTab";
			}
			ConsoleAction.RegisterConsoleScripts(Page);
			ScriptLink.RegisterOnDemand(Page, "SP.Publishing.js", localizable: false);
		}
		if (!inVariationsSourceWeb)
		{
			ribbon.TrimById(text + ".Variations.Update");
			if (!MultiLingualResourceList.IsMultiLingualResource(contextualList))
			{
				ribbon.TrimById(text + ".Variations.Settings");
			}
		}
		if (!inVariationsWeb || inVariationsSourceWeb)
		{
			TrimTranslationRibbon(ribbon);
		}
		else
		{
			AddTranslationControls(ribbon, isListView: true);
		}
	}

	private void AddTranslationControls(SPRibbon ribbon, bool isListView)
	{
		CommonUtilities.ConfirmNotNull(ribbon, "ribbon");
		using IsMachineTranslationEnabledCustomAction isMachineTranslationEnabledCustomAction = new IsMachineTranslationEnabledCustomAction();
		using IsVendorTranslationEnabledCustomAction isVendorTranslationEnabledCustomAction = new IsVendorTranslationEnabledCustomAction();
		if (isMachineTranslationEnabledCustomAction.IsMachineTranslationEnabled)
		{
			if (isListView)
			{
				Controls.Add(isMachineTranslationEnabledCustomAction);
				Controls.Add(new MachineTranslateTranslationInferAction(checkTranslationEnabled: false));
			}
			Controls.Add(new MachineTranslateTranslationAction(checkTranslationEnabled: false));
		}
		if (isVendorTranslationEnabledCustomAction.IsVendorTranslationEnabled)
		{
			if (isListView)
			{
				Controls.Add(isVendorTranslationEnabledCustomAction);
				Controls.Add(new ExportInferTranslationAction(checkTranslationEnabled: false));
			}
			Controls.Add(new ExportExplicitTranslationAction(checkTranslationEnabled: false));
		}
		if (!isVendorTranslationEnabledCustomAction.IsVendorTranslationEnabled && !isMachineTranslationEnabledCustomAction.IsMachineTranslationEnabled)
		{
			TrimTranslationRibbon(ribbon);
			return;
		}
		Controls.Add(new ImportTranslationAction());
		Controls.Add(new DisplayTranslationStatusAction());
	}

	private static void TrimTranslationRibbon(SPRibbon ribbon)
	{
		CommonUtilities.ConfirmNotNull(ribbon, "ribbon");
		ribbon.TrimById("Ribbon.VariationsTabGroup.VariationsDoclibTab.Translation");
		ribbon.TrimById("Ribbon.VariationsListTabGroup.VariationsListTab.Translation");
		ribbon.TrimById("Ribbon.VariationsTab.Translation");
	}

	private static bool needsVariationsUpdateButtons()
	{
		SPList contextualList = ConsoleUtilities.ContextualList;
		if (contextualList != null && contextualList.DoesUserHavePermissions(SPBasePermissions.EditListItems))
		{
			return true;
		}
		return false;
	}

	private void DoDeviceChannelsListDefaultViewRelatedConfiguration(SPRibbon ribbon)
	{
		if (SPContext.Current.Site.CompatibilityLevel >= 15)
		{
			SPList contextualList = ConsoleUtilities.ContextualList;
			if (contextualList != null && contextualList.RootFolder.Url == "DeviceChannels")
			{
				ribbon.EnableVisibilityContext("MobileChannelVisibilityContext");
				ribbon.Minimized = false;
				ribbon.ServerRendered = true;
				ribbon.Visible = true;
				Controls.Add(new DeviceChannelReorderingAction());
				RegisterDeleteConfirmationMessageForDeviceChannels();
			}
		}
	}

	private void RegisterDeleteConfirmationMessageForDeviceChannels()
	{
		SPWeb web = SPContext.Current.Web;
		SPList mobileChannelsList = Microsoft.SharePoint.Publishing.Mobile.Utilities.GetMobileChannelsList(web);
		if (mobileChannelsList != null)
		{
			string text = mobileChannelsList.ID.ToString("B").ToUpperInvariant();
			string scriptLiteralToEncode = ((!web.RecycleBinEnabled) ? Resources.GetString("DeleteConfirmationMessageForDeviceChannels") : Resources.GetString("RecycleConfirmationMessageForDeviceChannels"));
			string script = string.Format(CultureInfo.InvariantCulture, "SP.SOD.executeOrDelayUntilScriptLoaded(function(){{SP.ListOperation.Overrides.overrideDeleteConfirmation('{0}','{1}');}},'SP.Core.js');", new object[2]
			{
				text,
				SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode)
			});
			SPPageContentManager.RegisterStartupScript(Page, typeof(PublishingRibbon), "DeleteConfirmationMessageUpdaterScriptKey", script);
		}
		else
		{
			string text2 = string.Empty;
			if (web != null && web.ServerRelativeUrl != null)
			{
				text2 = web.ServerRelativeUrl;
			}
			ULS.SendTraceTag(1857156u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "The device channels list wasn't found in web '{0}'. Please check that the device channels list exists. If it doesn't, recreate the list by disabling and enabling the PublishingMobile hidden feature at the site level.", text2);
		}
	}

	private static void TrimUnnecessaryRibbonElements(SPRibbon ribbon)
	{
		ribbon.TrimById("Ribbon.WikiPageTab.PageActions");
		if (ConsoleUtilities.ContextualListItemCached != null && !ConsoleUtilities.ContextualListItemCached.IsPublishingPage)
		{
			ribbon.TrimById("Ribbon.WikiPageTab.PubPageActions.ChangePageLayout");
		}
		if (Microsoft.SharePoint.Publishing.Mobile.Utilities.IsPublishingMobileInUse)
		{
			ribbon.TrimById("Ribbon.WikiPageTab.PubPageActions.Preview");
		}
		else
		{
			ribbon.TrimById("Ribbon.WikiPageTab.PubPageActions.PreviewMenu");
		}
		if (!SPContext.Current.Site.IsSmallBusinessWebsite())
		{
			ribbon.TrimById("Ribbon.WikiPageTab.EditAndCheckout.SaveAndPublish");
			ribbon.TrimById("Ribbon.EditingTools.CPEditTab.EditAndCheckout.SaveAndPublish");
		}
	}

	internal bool IsRibbonVisible()
	{
		return SPRibbon.GetCurrent(Page)?.CommandUIVisible ?? false;
	}

	internal void HideRibbonAndStatusBarAndSiteActionsMenu()
	{
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (current != null)
		{
			current.CommandUIVisible = false;
		}
		SiteActions current2 = SiteActions.GetCurrent(Page);
		if (current2 != null)
		{
			current2.Visible = false;
		}
		HideStatusBar();
	}

	internal void SetRibbonAndStatusBarVisibility(SPRibbon ribbon)
	{
		bool flag = SPContext.Current.Web != null && ConsoleVisibleUtilities.IsRibbonAlwaysShownByDefault(SPContext.Current.Web);
		if (ConsoleVisibleUtilities.GetConsoleFullyVisible() || flag)
		{
			ribbon.CommandUIVisible = true;
			return;
		}
		ribbon.CommandUIVisible = false;
		if (!ConsoleVisibleUtilities.ForceShowStatusBar)
		{
			HideStatusBar();
		}
	}

	internal void HideStatusBar()
	{
		string script = "document.onreadystatechange=fnRemoveAllStatus; function fnRemoveAllStatus(){removeAllStatus(true)};";
		SPPageContentManager.RegisterClientScriptBlock(Page, typeof(PublishingRibbon), "statusBarRemover", script);
	}

	private void ConfigureRibbonForFriendlyUrlPages(SPRibbon ribbon)
	{
		if (TaxonomyNavigation.AreFriendlyUrlsEnabledForWeb(SPContext.Current.Web))
		{
			Controls.Add(new EditPageUrlsAction());
			TaxonomyNavigationContext current = TaxonomyNavigationContext.Current;
			if (current != null && current.HasFriendlyUrl)
			{
				ribbon.TrimById("Ribbon.WikiPageTab.Manage.DeletePage");
				Controls.Add(new DeleteFriendlyUrlPageAction());
				Controls.Add(new EditTermPropertiesAction());
			}
			else
			{
				ribbon.TrimById("Ribbon.WikiPageTab.Manage.DeleteFriendlyUrlPage");
				ribbon.TrimById("Ribbon.WikiPageTab.Manage.PageProperties.Menu.PageProperties.EditTermProperties");
			}
		}
		else
		{
			ribbon.TrimById("Ribbon.WikiPageTab.EditAndCheckout.CopySharedPage");
			ribbon.TrimById("Ribbon.WikiPageTab.Manage.PageProperties.Menu.PageProperties.EditTermProperties");
			ribbon.TrimById("Ribbon.WikiPageTab.Manage.PageUrls");
			ribbon.TrimById("Ribbon.WikiPageTab.Manage.DeleteFriendlyUrlPage");
		}
	}

	private void AddRTEControls()
	{
		Controls.Add(new SpellCheckV4Action());
		Controls.Add(new RTEV4Action());
		Controls.Add(new ImageRenditionsRTEAction());
	}

	internal static void RegisterScriptListEnsuringFunction(Page page)
	{
		if (!SPPageContentManager.IsStartupScriptRegistered(page, typeof(PublishingRibbon), scriptListEnsuringFunctionRegistrationKey))
		{
			string script = "\r\nfunction EnsureScripts(scriptInfoList, finalFunction)\r\n{\r\nif (scriptInfoList.length == 0)\r\n{\r\nfinalFunction();\r\n}\r\nelse\r\n{\r\nvar scriptInfo = scriptInfoList.shift();\r\nvar rest = function () { EnsureScripts(scriptInfoList, finalFunction); };\r\nvar defd;\r\ntry\r\n{\r\neval('defd = typeof(' + scriptInfo[1] + ');');\r\n}\r\ncatch (e)\r\n{\r\ndefd = 'undefined';\r\n}\r\nvar ensureKey = scriptInfo[0];\r\nif (ensureKey == 'SP.Ribbon.js')\r\n{\r\nensureKey = 'ribbon';\r\n}\r\nif (scriptInfo[2])\r\n{\r\nEnsureScript(ensureKey, defd, null);\r\nExecuteOrDelayUntilScriptLoaded(rest, scriptInfo[0]);\r\n}\r\nelse\r\n{\r\nEnsureScript(ensureKey, defd, rest);\r\n}\r\n}\r\n}\r\nfunction PublishingRibbonUpdateRibbon()\r\n{\r\nvar pageManager = SP.Ribbon.PageManager.get_instance();\r\nif (pageManager)\r\n{\r\npageManager.get_commandDispatcher().executeCommand('appstatechanged', null);\r\n}\r\n}";
			SPPageContentManager.RegisterStartupScript(page, typeof(PublishingRibbon), scriptListEnsuringFunctionRegistrationKey, script);
		}
	}

	internal static string GetScriptLoadingScriptCode(string functionName, string scriptInfoList, string finalFunction)
	{
		string format = "\r\nfunction {0}()\r\n{{\r\nEnsureScripts({1}, {2});\r\n}}\r\nif (_spBodyOnLoadFunctionNames != null && !_spBodyOnLoadCalled)\r\n{{\r\n_spBodyOnLoadFunctionNames.push('{0}');\r\n}}\r\nelse\r\n{{\r\n{0}();\r\n}}";
		return string.Format(CultureInfo.InvariantCulture, format, new object[3] { functionName, scriptInfoList, finalFunction });
	}

	internal static void RegisterFilesOnDemand(Page page, Type type, Dictionary<string, bool> scriptList, string scriptKey, string scriptLoadingScript)
	{
		CommonUtilities.ConfirmNotNull(page, "page");
		CommonUtilities.ConfirmNotNull(type, "type");
		CommonUtilities.ConfirmNotNull(scriptList, "scriptList");
		CommonUtilities.ConfirmNotNullOrEmptyString(scriptKey, "scriptKey");
		CommonUtilities.ConfirmNotNullOrEmptyString(scriptLoadingScript, "scriptLoadingScript");
		if (SPPageContentManager.IsStartupScriptRegistered(page, type, scriptKey))
		{
			return;
		}
		StringBuilder stringBuilder = new StringBuilder();
		WikiEditPage wikiEditPage = page as WikiEditPage;
		foreach (KeyValuePair<string, bool> script in scriptList)
		{
			if (wikiEditPage != null)
			{
				stringBuilder.Append(ScriptLink.GetRegisterOnDemandScriptStatement(page, script.Key, script.Value));
			}
			else
			{
				ScriptLink.RegisterOnDemand(page, script.Key, script.Value);
			}
		}
		RegisterScriptListEnsuringFunction(page);
		stringBuilder.Append(scriptLoadingScript);
		SPPageContentManager.RegisterStartupScript(page, type, scriptKey, stringBuilder.ToString());
	}
}
