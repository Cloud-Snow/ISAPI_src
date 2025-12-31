using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents an action that is displayed in the Editing Menu and other action user interfaces (UIs).</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class ConsoleAction : WebControl, IPostBackEventHandler
{
	private string navigateUrl;

	private string imageUrl;

	private string displayText;

	private string description;

	private static string defaultScriptsLoadingScript;

	private static string defaultScriptsLoadingScriptKey = "PublishingConsoleActionScripts";

	private static readonly Dictionary<string, bool> DefaultScriptList = new Dictionary<string, bool>
	{
		{ "SP.Ribbon.js", false },
		{ "SP.UI.Pub.Ribbon.js", false },
		{ "SP.Publishing.Resources.resx", false }
	};

	/// <summary>Gets the <paramref name="href" /> value of a <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> object.</summary>
	/// <returns>Either a URL for navigation or ECMAScript that runs when a user clicks the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> object.</returns>
	public virtual string NavigateUrl
	{
		get
		{
			if (navigateUrl != null)
			{
				return navigateUrl;
			}
			return string.Empty;
		}
		set
		{
			navigateUrl = value;
		}
	}

	/// <summary>Gets the URL of the image to be displayed when using this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> object.</summary>
	/// <returns>The URL of the image to be displayed when using this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> object.</returns>
	public virtual string ImageUrl
	{
		get
		{
			if (imageUrl != null)
			{
				return imageUrl;
			}
			return string.Empty;
		}
		set
		{
			imageUrl = value;
		}
	}

	/// <summary>Gets or sets the text to be displayed as part of this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> object.</summary>
	/// <returns>The text to be shown as part of this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> object.</returns>
	public virtual string DisplayText
	{
		get
		{
			if (displayText != null)
			{
				return displayText;
			}
			return string.Empty;
		}
		set
		{
			displayText = value;
		}
	}

	public virtual string Description
	{
		get
		{
			if (description != null)
			{
				return description;
			}
			return string.Empty;
		}
		set
		{
			description = value;
		}
	}

	/// <summary>Gets an object that represents the user rights to use this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> object.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> rights mask representing the required rights.</returns>
	public abstract SPBasePermissions UserRights { get; }

	/// <summary>Gets an object that represents the authoring states required for this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> object to be enabled in the current context.</summary>
	/// <returns>The states required for this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> object to be available.</returns>
	public virtual AuthoringStates RequiredStates => AuthoringStates.EmptyMask;

	internal virtual AuthoringStatesEx RequiredStatesEx => AuthoringStatesEx.EmptyMask;

	private static string DefaultScriptsLoadingScript
	{
		get
		{
			if (defaultScriptsLoadingScript == null)
			{
				string scriptInfoList = "\r\n[['SP.Ribbon.js', 'SP.Ribbon', true],\r\n['SP.Publishing.Resources.resx', 'SP.Publishing.Resources', false],\r\n['SP.UI.Pub.Ribbon.js', 'Pub.Ribbon', true]]";
				defaultScriptsLoadingScript = PublishingRibbon.GetScriptLoadingScriptCode("EnsurePublishingConsoleActionScripts", scriptInfoList, "PublishingRibbonUpdateRibbon");
			}
			return defaultScriptsLoadingScript;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> class.</summary>
	protected ConsoleAction()
	{
		navigateUrl = string.Empty;
		displayText = string.Empty;
		if (SPContext.Current.Web.UIVersion == 3)
		{
			Enabled = false;
			Visible = false;
		}
	}

	public virtual bool IsCurrentlyEnabled()
	{
		AuthoringStates currentState = ConsoleNode.CurrentState(Page);
		return IsCurrentlyEnabled(currentState);
	}

	/// <summary>Determines whether the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> is currently enabled.</summary>
	/// <returns>True if the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> is currently enabled; otherwise, False.</returns>
	/// <param name="currentState">Bitmask of <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> class that represents the current state of the page.</param>
	public virtual bool IsCurrentlyEnabled(AuthoringStates currentState)
	{
		if (!ConsoleNode.IsValidStateForNode(RequiredStates, currentState))
		{
			return false;
		}
		AuthoringStatesEx requiredStatesEx = RequiredStatesEx;
		if (requiredStatesEx != AuthoringStatesEx.EmptyMask)
		{
			AuthoringStatesEx authoringStatesEx = ConsoleNode.CurrentStateEx();
			if ((authoringStatesEx & requiredStatesEx) != requiredStatesEx)
			{
				return false;
			}
		}
		return true;
	}

	/// <summary>Represents code that is executed on the server when this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> object is clicked.</summary>
	/// <param name="eventArgument">Standard <paramref name="eventArgument" /> submitted from the Web browser.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public virtual void RaisePostBackEvent(string eventArgument)
	{
	}

	/// <summary>Causes the specified exception to display information about the error in the console error display.</summary>
	/// <param name="e">Exception that caused the error message to be displayed.</param>
	/// <param name="myError">
	///   <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleError" /> that represents the current error message and options.</param>
	public virtual void ShowError(Exception e, ConsoleError myError)
	{
		ConsoleUtilities.ShowError(e, myError);
	}

	/// <summary>Refreshes the <see cref="T:Microsoft.SharePoint.SPListItem" /> object that represents the current <see cref="T:Microsoft.SharePoint.Publishing.PublishingPage" /> object.</summary>
	public static void RefreshCurrentItemAfterUpdate()
	{
		CachedObjectFactoryUtils.FlushCurrentItemCachedState();
	}

	internal bool EnsureAllRequiredFieldsPopulated()
	{
		if (ConsoleUtilities.ContextualListItem.MissingRequiredFields)
		{
			ConsoleNode consoleNode = new ConsoleNode();
			ConsoleNode consoleNode2 = new ConsoleNode(consoleNode);
			consoleNode2.Action = new EditListItemPropertiesAction();
			consoleNode2.Action.ID = "checkinErrorActionUpdateProperties";
			consoleNode.ChildConsoleNodes.Add(consoleNode2);
			ShowError(new SPException(), new ConsoleError(SPResource.GetString("CheckInWithMissingFields"), consoleNode));
			return false;
		}
		return true;
	}

	internal bool EnsureItemSavedIfEditMode(bool forceSave)
	{
		return EnsureItemSavedIfEditMode(forceSave, null, null);
	}

	internal bool EnsureItemSavedIfEditMode(bool forceSave, string eventArgument, string postBackEventArgument)
	{
		bool result = false;
		if (ConsoleUtilities.FormContextMode == SPControlMode.Edit && WebPartManager.GetCurrentWebPartManager(Page).Personalization.Scope == PersonalizationScope.Shared)
		{
			if (SPContext.Current.Web.UIVersion >= 4)
			{
				PublishingPageStateControl currentPublishingPageStateControl = PublishingPageStateControl.GetCurrentPublishingPageStateControl(Page);
				if (currentPublishingPageStateControl != null)
				{
					if (eventArgument != null)
					{
						string text = postBackEventArgument + "Overwrite";
						string text2 = postBackEventArgument + "DiscardChanges";
						if (eventArgument == postBackEventArgument)
						{
							string postBackEventReference = Page.ClientScript.GetPostBackEventReference(this, text);
							string postBackEventReference2 = Page.ClientScript.GetPostBackEventReference(this, text2);
							result = currentPublishingPageStateControl.EnsureItemSavedIfEditMode(forceSave, postBackEventReference, postBackEventReference2);
						}
						else if (eventArgument == text)
						{
							result = currentPublishingPageStateControl.EnsureItemSavedIfEditMode(forceSave: true);
						}
						else if (eventArgument == text2)
						{
							result = true;
						}
					}
					else
					{
						result = currentPublishingPageStateControl.EnsureItemSavedIfEditMode(forceSave);
					}
				}
				else
				{
					ULS.SendTraceTag(1681225061u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "PublishingPageStateControl instance cannot be found.");
				}
			}
			else
			{
				try
				{
					Page.Validate();
					if (Page.IsValid)
					{
						SPContext context = SPContext.GetContext(HttpContext.Current);
						if (context.Item is SPListItem sPListItem)
						{
							if (forceSave || ConsoleContext.AuthoringItemVersion == ConsoleContext.CurrentItemVersion)
							{
								sPListItem.Update();
								ULS.SendTraceTag(929459300u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Console: Current page saved: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
								ConsoleContext.AuthoringItemVersion = ConsoleUtilities.GetListItemVersion(sPListItem);
								result = true;
							}
							else
							{
								ULS.SendTraceTag(929459301u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Console: Current page not saved due to version conflict: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
								result = false;
								ConsoleNode consoleNode = new ConsoleNode();
								ConsoleNode consoleNode2 = new ConsoleNode(consoleNode);
								consoleNode2.Action = new PreviewExistingPublishingPageAction();
								consoleNode2.Action.ID = "savePageErrorActionPreviewExisting";
								consoleNode.ChildConsoleNodes.Add(consoleNode2);
								ConsoleNode consoleNode3 = new ConsoleNode(consoleNode);
								consoleNode3.Action = new ForceSavePublishingPageAction();
								consoleNode3.Action.ID = "savePageErrorActionForceSave";
								consoleNode.ChildConsoleNodes.Add(consoleNode3);
								ConsoleNode consoleNode4 = new ConsoleNode(consoleNode);
								consoleNode4.Action = new ExitWithoutSavingAction();
								consoleNode4.Action.ID = "savePageErrorActionExitNoSave";
								consoleNode.ChildConsoleNodes.Add(consoleNode4);
								ShowError(new SPException(), new ConsoleError(Resources.GetString("ErrorFileVersionConflict"), consoleNode));
							}
						}
					}
					else
					{
						ULS.SendTraceTag(929459302u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Console: Failed to save due to page validation");
						string message = Resources.GetString("ConsoleSaveErrorMessage");
						SPFieldValidationException e = new SPFieldValidationException(message);
						ConsoleNode consoleNode5 = new ConsoleNode();
						ConsoleNode consoleNode6 = new ConsoleNode(consoleNode5);
						consoleNode6.Action = new ExitWithoutSavingAction();
						consoleNode6.Action.ID = "savePageErrorActionExitNoSave";
						consoleNode5.ChildConsoleNodes.Add(consoleNode6);
						ShowError(e, new ConsoleError(message, consoleNode5));
					}
				}
				catch (SPException ex)
				{
					ULS.SendTraceTag(929459303u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to save page: {0}", ex.Message);
					ConsoleNode consoleNode7 = new ConsoleNode();
					consoleNode7.UserRights = SPBasePermissions.EmptyMask;
					ConsoleNode consoleNode8 = new ConsoleNode(consoleNode7);
					consoleNode8.Action = new ExitWithoutSavingAction();
					consoleNode8.Action.ID = "savePageErrorActionExitNoSave";
					consoleNode7.ChildConsoleNodes.Add(consoleNode8);
					SPFile contextualFile = ConsoleUtilities.ContextualFile;
					if (contextualFile != null && ConsoleUtilities.IsCheckedOutByOtherUser(contextualFile))
					{
						ConsoleNode consoleNode9 = new ConsoleNode(consoleNode7);
						consoleNode9.Action = new CheckOutOverrideAction();
						consoleNode9.Action.ID = "savePageErrorActionOverrideCheckout";
						consoleNode7.ChildConsoleNodes.Add(consoleNode9);
					}
					ShowError(ex, new ConsoleError(ex.Message, consoleNode7));
				}
				finally
				{
					CachedObjectFactoryUtils.FlushCurrentItemCachedState();
				}
			}
		}
		else
		{
			result = true;
		}
		return result;
	}

	public virtual void RegisterClientData()
	{
	}

	public virtual string[] GetRibbonTabIdsWhereConsoleActionIsShown()
	{
		return null;
	}

	protected virtual bool ShouldRenderWithoutTabs()
	{
		return false;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	internal bool AreTabsShowing()
	{
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (current == null || !current.CommandUIVisible)
		{
			return false;
		}
		string[] ribbonTabIdsWhereConsoleActionIsShown = GetRibbonTabIdsWhereConsoleActionIsShown();
		if (ribbonTabIdsWhereConsoleActionIsShown != null)
		{
			string[] array = ribbonTabIdsWhereConsoleActionIsShown;
			foreach (string tabId in array)
			{
				if (current.IsTabAvailable(tabId))
				{
					return true;
				}
			}
		}
		return ShouldRenderWithoutTabs();
	}

	protected void RegisterDefaultScript()
	{
		RegisterConsoleScripts(Page);
	}

	internal static void RegisterConsoleScripts(Page page)
	{
		PublishingRibbon.RegisterFilesOnDemand(page, typeof(ConsoleAction), DefaultScriptList, defaultScriptsLoadingScriptKey, DefaultScriptsLoadingScript);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RenderBeginTag(HtmlTextWriter writer)
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RenderEndTag(HtmlTextWriter writer)
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		Page.PreRenderComplete += PagePreRenderComplete;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected virtual void PagePreRenderComplete(object sender, EventArgs e)
	{
		if (SPContext.Current.Web.UIVersion >= 4 && AreTabsShowing() && IsCurrentlyEnabled())
		{
			RegisterClientData();
		}
	}

	protected void RedirectToNavigateUrl(string eventArgument, string postBackEventArgument)
	{
		string text = NavigateUrl;
		if (text == ConsoleUtilities.DeadLink)
		{
			ULS.SendTraceTag(1668769587u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "No navigation url for page {0}", CommonUtilities.CurrentUri);
		}
		else if (EnsureItemSavedIfEditMode(forceSave: false, eventArgument, postBackEventArgument))
		{
			ConsoleUtilities.CleanRedirect(text, encodeUrl: true, endResponse: true);
		}
	}

	protected string GetConfirmJSWithPageHead(string resourceKey, string postbackArgument)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("javascript:");
		stringBuilder.Append("if (confirm('");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(string.Format(CultureInfo.CurrentCulture, Resources.GetString(resourceKey))));
		stringBuilder.Append("')) ");
		stringBuilder.Append(Page.ClientScript.GetPostBackEventReference(this, postbackArgument));
		return stringBuilder.ToString();
	}
}
