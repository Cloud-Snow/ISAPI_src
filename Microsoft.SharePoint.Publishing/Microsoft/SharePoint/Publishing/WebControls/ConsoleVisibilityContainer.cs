using System;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Container that governs whether contained controls are displayed, based on user preference and page state.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Designer(typeof(ConsoleDesigner))]
[ParseChildren(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ConsoleVisibilityContainer : WebControl
{
	internal const string CachedStatesId = "currentVisibilityStates";

	private bool visibleByDefault;

	private bool showOnError;

	private bool showOnUserPreference;

	private bool showOnNonPublished;

	/// <summary>Gets or sets the Boolean value of whether to show this control in the absence of a user preference.</summary>
	/// <returns>true to show the controls in the absence of user preference; otherwise, false.</returns>
	public bool VisibleByDefault
	{
		get
		{
			return visibleByDefault;
		}
		set
		{
			visibleByDefault = value;
			if (visibleByDefault)
			{
				HttpContext current = HttpContext.Current;
				current.Items["DefaultConsoleVisibility"] = "true";
			}
		}
	}

	internal ConsoleVisibilityStates VisibilityStates => (ConsoleVisibilityStates)((showOnError ? 1 : 0) | (showOnNonPublished ? 4 : 0) | (showOnUserPreference ? 2 : 0));

	/// <summary>Gets or sets whether to show this container when an error occurs in an editing or authoring operation.</summary>
	public bool ShowOnError
	{
		get
		{
			return showOnError;
		}
		set
		{
			showOnError = value;
		}
	}

	/// <summary>Gets or sets whether this container is displayed when the user chooses to see optional controls.</summary>
	public bool ShowOnUserPreference
	{
		get
		{
			return showOnUserPreference;
		}
		set
		{
			showOnUserPreference = value;
		}
	}

	/// <summary>Gets or sets whether this container is displayed when the current page is not a published version.</summary>
	public bool ShowOnNonPublished
	{
		get
		{
			return showOnNonPublished;
		}
		set
		{
			showOnNonPublished = value;
		}
	}

	/// <summary>Creates an instance of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleVisibilityContainer" /> class.</summary>
	public ConsoleVisibilityContainer()
	{
		Visible = true;
	}

	/// <summary>Overrides the ASP.NET OnLoad method.</summary>
	/// <param name="e">An <see cref="T:System.EventArgs" /> object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		if (!ConsoleUtilities.CheckPermissions(SPBasePermissions.EditListItems))
		{
			Visible = false;
			disableControlsRecursive(Controls, disable: true);
		}
		else
		{
			ConsoleVisibilityStates consoleVisibilityStates = CurrentState(useCachedState: true, Page);
			ConsoleVisibilityStates consoleVisibilityStates2 = (ConsoleVisibilityStates)6;
			if ((consoleVisibilityStates & consoleVisibilityStates2) == 0 && (VisibilityStates & ConsoleVisibilityStates.Error) != ConsoleVisibilityStates.Error)
			{
				Visible = false;
				disableControlsRecursive(Controls, disable: true);
			}
			else
			{
				Visible = true;
				disableControlsRecursive(Controls, disable: false);
			}
		}
		base.OnLoad(e);
	}

	/// <summary>Overrides the ASP.NET OnPreRender method.</summary>
	/// <param name="e">An <see cref="T:System.EventArgs" /> object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		if ((CurrentState(useCachedState: false, Page) & (ConsoleVisibilityStates)6) != ConsoleVisibilityStates.Never && ConsoleUtilities.GetCurrentError() == null && ConsoleContext.AuthoringItemVersion != ConsoleContext.CurrentItemVersion)
		{
			ConsoleNode consoleNode = new ConsoleNode();
			ConsoleNode consoleNode2 = new ConsoleNode(consoleNode);
			consoleNode2.Action = new PreviewExistingPublishingPageAction();
			consoleNode2.Action.ID = "savePageErrorActionPreviewExisting";
			consoleNode.ChildConsoleNodes.Add(consoleNode2);
			if (ConsoleUtilities.FormContextMode == SPControlMode.Edit)
			{
				ConsoleNode consoleNode3 = new ConsoleNode(consoleNode);
				consoleNode3.Action = new ForceSavePublishingPageAction();
				consoleNode3.Action.ID = "savePageErrorActionForceSave";
				consoleNode.ChildConsoleNodes.Add(consoleNode3);
			}
			ConsoleNode consoleNode4 = new ConsoleNode(consoleNode);
			consoleNode4.Action = new ExitWithoutSavingAction();
			consoleNode4.Action.ID = "savePageErrorActionExitNoSave";
			consoleNode.ChildConsoleNodes.Add(consoleNode4);
			ConsoleUtilities.ShowError(new SPException(), new ConsoleError(Resources.GetString("ErrorFileVersionConflict"), consoleNode));
		}
		base.OnPreRender(e);
	}

	/// <summary>Overrides the ASP.NET Render method.</summary>
	/// <param name="writer">The <see cref="T:System.Web.UI.HtmlTextWriter" /> object that receives the control content.</param>
	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter writer)
	{
		if ((VisibilityStates & CurrentState(useCachedState: false, Page)) != ConsoleVisibilityStates.Never)
		{
			base.Render(writer);
		}
	}

	internal static ConsoleVisibilityStates CurrentState(bool useCachedState, Page page)
	{
		ConsoleVisibilityStates consoleVisibilityStates = ConsoleVisibilityStates.Never;
		HttpContext current = HttpContext.Current;
		bool flag = false;
		if (current.Items["currentVisibilityStates"] != null)
		{
			consoleVisibilityStates = (ConsoleVisibilityStates)current.Items["currentVisibilityStates"];
			flag = true;
		}
		else
		{
			if (ConsoleVisibleUtilities.GetConsoleVisibleCookieValue() || ConsoleUtilities.FormContextMode == SPControlMode.Edit)
			{
				consoleVisibilityStates |= ConsoleVisibilityStates.UserPreference;
			}
			bool flag2;
			if (ConsoleVisibleUtilities.CurrentCachedPageIsPublishedVersion())
			{
				flag2 = true;
			}
			else
			{
				ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
				flag2 = contextualListItemCached != null && (!contextualListItemCached.HasFile || contextualListItemCached.Level == SPFileLevel.Published);
			}
			if (!flag2)
			{
				consoleVisibilityStates |= ConsoleVisibilityStates.NonPublished;
			}
		}
		if ((useCachedState && flag) || (consoleVisibilityStates & ConsoleVisibilityStates.Error) == ConsoleVisibilityStates.Error)
		{
			return consoleVisibilityStates;
		}
		if (ConsoleUtilities.GetContextualControlMode(page) == SPControlMode.Edit)
		{
			consoleVisibilityStates |= ConsoleVisibilityStates.UserPreference;
		}
		if (ConsoleUtilities.GetCurrentError() != null || ((ConsoleUtilities.GetCurrentReminder() != null || ConsoleUtilities.GetCurrentMessage() != null) && consoleVisibilityStates != ConsoleVisibilityStates.Never))
		{
			consoleVisibilityStates |= ConsoleVisibilityStates.Error;
		}
		current.Items["currentVisibilityStates"] = consoleVisibilityStates;
		return consoleVisibilityStates;
	}

	private static void disableControlsRecursive(ControlCollection controls, bool disable)
	{
		foreach (Control control in controls)
		{
			if (control != null)
			{
				control.Visible = !disable;
				if (control is ConsoleDataSource consoleDataSource)
				{
					consoleDataSource.Enabled = !disable;
				}
			}
			if (control.HasControls())
			{
				disableControlsRecursive(control.Controls, disable);
			}
		}
	}
}
