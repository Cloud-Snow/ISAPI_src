using System;
using System.Globalization;
using System.Security.Permissions;
using System.Threading;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Represents a hierarchical data source containing a tree of console nodes.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ConsoleDataSource : WebControl, IHierarchicalDataSource
{
	internal const string ResourcesLink = "consoleCheckResourcesLink";

	private ConsoleNode rootNode;

	private ConsoleNode untrimmedRootNode;

	private ConsolePostBackContainer postBackContainer;

	private AuthoringStates currentState;

	private bool isDataSourcePopulated;

	private bool pageCheckOutAttempted;

	private bool hideDisabledItems;

	private static readonly object EventDataSourceChanged = new object();

	private static string prevMode = "PreviousAuthoringControlMode";

	private static string prevVersion = "PreviousAuthoringItemVersion";

	private static string prevUser = "PreviousAuthoringItemOwner";

	private bool loadHasBeenDoneAlready;

	/// <summary>Gets the ConsoleNode bject which represents the root of the tree represented in this HierarchicalDataSource object.</summary>
	/// <returns>A ConsoleNode representing the root node of the data source.</returns>
	public ConsoleNode RootNode => rootNode;

	/// <summary>Gets or sets a value indicating whether disabled items are viewable.</summary>
	/// <returns>true if disabled items are hidden; otherwise, foalse.</returns>
	public bool HideDisabledItems
	{
		get
		{
			return hideDisabledItems;
		}
		set
		{
			hideDisabledItems = value;
		}
	}

	internal ConsoleNode UntrimmedRootNode
	{
		get
		{
			return untrimmedRootNode;
		}
		set
		{
			untrimmedRootNode = value;
		}
	}

	private SPControlMode PreviousControlMode
	{
		get
		{
			if (ViewState[prevMode] == null)
			{
				return SPControlMode.Invalid;
			}
			return (SPControlMode)ViewState[prevMode];
		}
		set
		{
			ViewState[prevMode] = value;
		}
	}

	private string AuthoredItemVersion
	{
		get
		{
			return ViewState[prevVersion].ToString();
		}
		set
		{
			ViewState[prevVersion] = value;
		}
	}

	private string AuthoredItemOwner
	{
		get
		{
			return ViewState[prevUser].ToString();
		}
		set
		{
			ViewState[prevUser] = value;
		}
	}

	/// <summary>Handles the DataSourceChanged event.</summary>
	public event EventHandler DataSourceChanged
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		add
		{
			base.Events.AddHandler(EventDataSourceChanged, value);
		}
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		remove
		{
			base.Events.RemoveHandler(EventDataSourceChanged, value);
		}
	}

	/// <summary>Initializes a new instance of the ConsoleDataSource object with no root ConsoleNode object.</summary>
	public ConsoleDataSource()
	{
		rootNode = new ConsoleNode();
		untrimmedRootNode = new ConsoleNode();
		postBackContainer = null;
		currentState = AuthoringStates.EmptyMask;
		pageCheckOutAttempted = false;
	}

	/// <summary>Initializes a new instance of the ConsoleDataSource object.</summary>
	/// <param name="rootTreeNode">A ConsoleNode that specifies the root of the tree being represented.</param>
	public ConsoleDataSource(ConsoleNode rootTreeNode)
	{
		rootNode = new ConsoleNode();
		untrimmedRootNode = rootTreeNode;
		postBackContainer = null;
		currentState = AuthoringStates.EmptyMask;
		pageCheckOutAttempted = false;
	}

	/// <summary>Gets the data source view object for the ConsoleDataSource control.</summary>
	/// <param name="viewPath">The path upon which the view is based.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public HierarchicalDataSourceView GetHierarchicalView(string viewPath)
	{
		if (!isDataSourcePopulated)
		{
			PopulateDataSource();
		}
		return new ConsoleDataSourceView(this, viewPath);
	}

	/// <summary>Populates the ConsoleDataSource based on the specified ConsoleNode as the root.</summary>
	public virtual void PopulateDataSource()
	{
		ULS.SendTraceTag(913274478u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Begin Populate DataSource.");
		if (Visible || Enabled)
		{
			currentState = ConsoleNode.CurrentState(Page);
			ULS.SendTraceTag(913274479u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ConsoleNodeCollection to be context trimmed for DataSource.");
			rootNode = trimActionTreeForContext(rootNode);
			ULS.SendTraceTag(913274480u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ConsoleNodeCollection has been context trimmed for DataSource.");
		}
		isDataSourcePopulated = true;
		ULS.SendTraceTag(913274481u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "End Populate DataSource.");
	}

	internal void LoadDataSource()
	{
		ULS.SendTraceTag(913274482u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ConsoleNodeCollection to be security trimmed for DataSource.");
		rootNode = ConsoleNode.TrimNodeForSecurity(this, untrimmedRootNode);
		ULS.SendTraceTag(913274483u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ConsoleNodeCollection has been security trimmed for DataSource.");
		postBackContainer = new ConsolePostBackContainer(rootNode);
		Controls.Add(postBackContainer);
		EnsurePageNotInLockingWorkflowIfInEditMode();
		if (ConsoleUtilities.ContextualWeb.UIVersion == 3)
		{
			EnsurePageCheckedOutIfInEditMode();
			SetSaveOverlapProtectionIfInEditMode();
		}
	}

	private ConsoleNode trimActionTreeForContext(ConsoleNode treeNode)
	{
		if (treeNode == null)
		{
			return null;
		}
		ConsoleNode childlessClone = treeNode.ChildlessClone;
		treeNode.ReadyToCreateChildNodes = true;
		childlessClone.Enabled = treeNode.IsCurrentlyEnabled(currentState);
		if (treeNode.IsSpecificallyHidden(currentState) || (!childlessClone.Enabled && (hideDisabledItems || childlessClone.HideIfDisabled)))
		{
			return null;
		}
		ConsoleNodeCollection childConsoleNodes = treeNode.ChildConsoleNodes;
		foreach (ConsoleNode item in childConsoleNodes)
		{
			ConsoleNode consoleNode = trimActionTreeForContext(item);
			if (consoleNode != null)
			{
				childlessClone.ChildConsoleNodes.Add(consoleNode);
			}
		}
		return childlessClone;
	}

	private void retrieveItemVersion()
	{
		if (ConsoleVisibleUtilities.CanConsoleCurrentlyBeVisible())
		{
			if (PreviousControlMode == SPControlMode.Invalid)
			{
				AuthoredItemVersion = ConsoleContext.CurrentItemVersion;
				AuthoredItemOwner = ConsoleContext.CurrentItemCheckoutOwnerId;
			}
			PreviousControlMode = ConsoleUtilities.FormContextMode;
			ConsoleContext.AuthoringItemVersion = AuthoredItemVersion;
			ConsoleContext.AuthoringItemCheckoutOwnerId = AuthoredItemOwner;
		}
	}

	private void persistItemVersion()
	{
		if (ConsoleVisibleUtilities.CanConsoleCurrentlyBeVisible())
		{
			AuthoredItemVersion = ConsoleContext.AuthoringItemVersion;
			AuthoredItemOwner = ConsoleContext.AuthoringItemCheckoutOwnerId;
		}
	}

	/// <summary>The Microsoft ASP.NET OnInit override.</summary>
	/// <param name="e">A System.EventArgs object that contains the information on the event.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		ConsoleUtilities.InitializeFormMode(Page);
	}

	/// <summary>Microsoft ASP.NET Onload override.</summary>
	/// <param name="e">A System.EventArgs object that contains the information on the event.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		if (!loadHasBeenDoneAlready)
		{
			if (!Page.IsPostBack)
			{
				retrieveItemVersion();
			}
			LoadDataSource();
			base.OnLoad(e);
			loadHasBeenDoneAlready = true;
		}
	}

	/// <summary>Forces the initialization and load events to be raised.</summary>
	/// <param name="e">A System.EventArgs object that contains the event information.</param>
	public void ForceInitLoad(EventArgs e)
	{
		OnInit(e);
		OnLoad(e);
	}

	/// <summary>Restores view-state information from a previous page request that was saved by the SaveViewState method.</summary>
	/// <param name="savedState">An object that represents the control state to be restored.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void LoadViewState(object savedState)
	{
		base.LoadViewState(savedState);
		retrieveItemVersion();
	}

	private static void returnCheckOutFailedOnEditModeError(string errorMessageName)
	{
		if (ConsoleUtilities.GetContextualFormModeFromPostedForm() != SPControlMode.Display)
		{
			HttpContext current = HttpContext.Current;
			SPUtility.Redirect(ConsoleUtilities.AddQueryStringParameterToUrl(ConsoleUtilities.CleanDisplayModeUrl(CommonUtilities.CurrentUri.AbsoluteUri), "AuthoringError", errorMessageName), SPRedirectFlags.DoNotEncodeUrl, current);
			return;
		}
		throw new SPException(Resources.GetFormattedString("CheckOutFailedGetRequestExceptionCase"));
	}

	private static void returnEditModeLockedByWorkflowError()
	{
		if (ConsoleUtilities.GetContextualFormModeFromPostedForm() != SPControlMode.Display)
		{
			HttpContext current = HttpContext.Current;
			SPUtility.Redirect(ConsoleUtilities.AddQueryStringParameterToUrl(ConsoleUtilities.CleanDisplayModeUrl(CommonUtilities.CurrentUri.AbsoluteUri), "AuthoringError", "EditModeLockedByWorkflow"), SPRedirectFlags.DoNotEncodeUrl, current);
		}
	}

	private void SetSaveOverlapProtectionIfInEditMode()
	{
		if (ConsoleUtilities.IsCurrentlyInSomeEditMode(Page))
		{
			SPPageContentManager.RegisterHiddenField(Page, "MSO_PageAlreadySaved", "0");
			string script = "\nvar saveOverlapPrevReadyState = '';\nif (document.onreadystatechange != null)\n{\n   saveOverlapPrevReadyState = document.onreadystatechange;\n}\ndocument.onreadystatechange=fnCheckIfPageAlreadySaved;\nfunction fnCheckIfPageAlreadySaved()\n{\n   if (document.readyState==\"complete\")\n   {\n      if (document.forms['" + SPHttpUtility.EcmaScriptStringLiteralEncode(Page.Form.Name) + "'].MSO_PageAlreadySaved.value == \"1\") {\n         if (g_bWarnBeforeLeave != undefined && g_bWarnBeforeLeave != null) { g_bWarnBeforeLeave = false; };\n             showConsoleMessage('" + SPHttpUtility.EcmaScriptStringLiteralEncode(Resources.GetFormattedString("NoClickingBackToEditMode")) + "', true);\n      }\n      if(saveOverlapPrevReadyState != null && saveOverlapPrevReadyState != '')\n      {\n          eval(saveOverlapPrevReadyState);\n      }\n   }\n}";
			string script2 = "function ConsoleExitWithoutSaving() {if (confirm('" + SPHttpUtility.EcmaScriptStringLiteralEncode(string.Format(CultureInfo.CurrentCulture, Resources.GetString("ExitNoSaveConfirmation"))) + "')) {g_bWarnBeforeLeave = false;window.navigate('" + SPHttpUtility.EcmaScriptStringLiteralEncode(ConsoleUtilities.CleanDisplayModeUrl(CommonUtilities.CurrentUri.OriginalString)) + "');}}";
			SPPageContentManager.RegisterClientScriptBlock(Page, typeof(ConsoleErrorDisplay), "exitWithoutSave", script2);
			SPPageContentManager.RegisterClientScriptBlock(Page, typeof(ConsoleDataSource), "avoidSaveConflict", script);
			SPPageContentManager.RegisterOnSubmitStatement(Page, typeof(ConsoleDataSource), "acknowledgeSave", "document.forms['" + SPHttpUtility.EcmaScriptStringLiteralEncode(Page.Form.Name) + "'].MSO_PageAlreadySaved.value = \"1\";");
			ScriptLink.Register(Page, "EditingMenu.js", SPUtility.ContextCompatibilityLevel < 15);
		}
	}

	private void EnsurePageCheckedOutIfInEditMode()
	{
		SPList contextualList = ConsoleUtilities.ContextualList;
		if (contextualList != null && contextualList.ForceCheckout && !pageCheckOutAttempted && ConsoleUtilities.IsCurrentlyInSomeEditMode(Page))
		{
			SPFile contextualFile = ConsoleUtilities.ContextualFile;
			if (contextualFile != null && WebPartManager.GetCurrentWebPartManager(Page).Personalization.Scope == PersonalizationScope.Shared)
			{
				if (contextualFile.CheckOutType == SPFile.SPCheckOutType.None)
				{
					if (!Page.IsPostBack && !ConsoleUtilities.ContextualWeb.AllowUnsafeUpdates)
					{
						ULS.SendTraceTag(913274484u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Current page can not be edited because it is a GET request: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
						returnCheckOutFailedOnEditModeError("NoUpdatesOnGetRequest");
					}
					else
					{
						contextualFile.CheckOut();
						contextualFile.Update();
						CachedObjectFactoryUtils.FlushCurrentItemCachedState();
					}
				}
				else if (ConsoleUtilities.IsCheckedOutByOtherUser(contextualFile))
				{
					ULS.SendTraceTag(913274485u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Current page can not be edited because it is checked out by another user: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
					returnCheckOutFailedOnEditModeError("AlreadyCheckedOut");
				}
			}
		}
		pageCheckOutAttempted = true;
	}

	private void EnsurePageNotInLockingWorkflowIfInEditMode()
	{
		bool flag = false;
		if (!ConsoleUtilities.AllowEditingDuringRunningWorkflow() && ConsoleUtilities.IsCurrentlyInSomeEditMode(Page))
		{
			ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
			if (contextualListItemCached != null)
			{
				foreach (CachedWorkflow workflow in contextualListItemCached.Workflows)
				{
					if ((workflow.InternalState & SPWorkflowState.Running) == SPWorkflowState.Running)
					{
						flag = WorkflowUtilities.DoesWorkflowCancelWhenItemEdited(workflow);
						if (flag)
						{
							break;
						}
					}
				}
			}
		}
		if (flag)
		{
			returnEditModeLockedByWorkflowError();
		}
	}

	/// <summary>ASP.NET OnPreRender override.</summary>
	/// <param name="e">A System.EventArgs object that contains the information on the event.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		if (!Visible && !Enabled)
		{
			return;
		}
		EnsurePageNotInLockingWorkflowIfInEditMode();
		if (ConsoleUtilities.ContextualWeb.UIVersion == 3)
		{
			EnsurePageCheckedOutIfInEditMode();
		}
		ICacheManager managerForContextSite = CacheManagerFactory.GetManagerForContextSite();
		ICachedPage pageForCurrentItem = managerForContextSite.ObjectFactory.GetPageForCurrentItem();
		bool flag = false;
		if (pageForCurrentItem != null)
		{
			string recordHoldStatusMessage = ConsoleUtilities.GetRecordHoldStatusMessage(pageForCurrentItem);
			if (!string.IsNullOrEmpty(recordHoldStatusMessage))
			{
				flag = true;
				ConsoleUtilities.SetCurrentMessage(new ConsoleMessage(recordHoldStatusMessage));
				ConsoleErrorDisplay.CurrentMessage.AlreadyEncoded = false;
			}
		}
		bool flag2 = false;
		if (!flag && (pageForCurrentItem == null || pageForCurrentItem.HasCheckedOutVersion))
		{
			flag2 = ConsoleUtilities.IsCheckedOutByOtherUser();
		}
		if (flag2)
		{
			ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
			string userLoginName = null;
			string userName = null;
			string userEmail = null;
			if (contextualListItemCached != null)
			{
				userLoginName = contextualListItemCached.CheckedOutByUserLoginName;
				userName = contextualListItemCached.CheckedOutByUserName;
				userEmail = contextualListItemCached.CheckedOutByUserEmail;
			}
			ConsoleUtilities.SetCurrentMessage(new ConsoleMessage(ConsoleUtilities.GetPageCheckedOutMessage(userLoginName, userName, userEmail)));
			ConsoleErrorDisplay.CurrentMessage.AlreadyEncoded = true;
		}
		bool flag3 = false;
		if (!flag && !flag2 && pageForCurrentItem != null && SPContext.Current.FileLevel != SPFileLevel.Published)
		{
			ICachedListItem contextualListItemCached2 = ConsoleUtilities.ContextualListItemCached;
			if (contextualListItemCached2 != null && contextualListItemCached2.ModerationStatusHasValue && contextualListItemCached2.ModerationStatus == SPModerationStatusType.Pending)
			{
				flag3 = true;
			}
		}
		if (flag3)
		{
			ConsoleNode consoleNode = new ConsoleNode();
			consoleNode.Action = new ShowUnapprovedResourcesAction();
			consoleNode.Action.ID = "consoleCheckResourcesLink";
			ConsoleUtilities.SetCurrentReminder(new ConsoleReminder(consoleNode));
		}
		ICachedListItem contextualListItemCached3 = ConsoleUtilities.ContextualListItemCached;
		if (contextualListItemCached3 != null)
		{
			CachedWorkflow runningDefaultApprovalWorkflow = WorkflowUtilities.GetRunningDefaultApprovalWorkflow(contextualListItemCached3);
			if (runningDefaultApprovalWorkflow != null && ((runningDefaultApprovalWorkflow.InternalState & SPWorkflowState.Terminated) == SPWorkflowState.Terminated || (runningDefaultApprovalWorkflow.InternalState & SPWorkflowState.Faulting) == SPWorkflowState.Faulting))
			{
				string format = SPHttpUtility.HtmlEncode(Resources.GetString("ErrorApprovalWorkflowFailure1"));
				string displayText = Resources.GetString("ErrorApprovalWorkflowFailure2");
				string text = ConsoleUtilities.GenerateActionAnchorTag(WorkflowStatusAction.GetWorkflowStatusUrl(runningDefaultApprovalWorkflow), displayText);
				string message = string.Format(Thread.CurrentThread.CurrentUICulture, format, new object[1] { text });
				ConsoleError consoleError = new ConsoleError(message);
				consoleError.AlreadyEncoded = true;
				ConsoleUtilities.SetCurrentError(consoleError);
			}
		}
		persistItemVersion();
		base.OnPreRender(e);
	}
}
