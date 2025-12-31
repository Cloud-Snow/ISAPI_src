using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a control that creates an item in a drop-down menu.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class MenuItemTemplate : Control, IPreRenderOverride
{
	private string m_text = string.Empty;

	private string m_textScript = string.Empty;

	private string m_title = string.Empty;

	private string m_description = string.Empty;

	private string m_descriptionScript = string.Empty;

	private string m_imageUrl = string.Empty;

	private string m_imageScript = string.Empty;

	private string m_clientOnClickScript = string.Empty;

	private string m_clientOnClickScriptContainingPrefixedUrl = string.Empty;

	private string m_clientOnClickNavigateUrl = string.Empty;

	private string m_hiddenScript = string.Empty;

	private int m_menuGroupId = int.MaxValue;

	private int m_sequence = int.MaxValue;

	private System.Web.UI.AttributeCollection m_attributes;

	private bool m_showOnlyIfUIVersionConfigurationEnabled;

	private Guid m_visibilityFeatureId = Guid.Empty;

	private string m_textToInit;

	private string m_imageUrlToInit;

	private string m_clientOnClickScriptToInit;

	private string clientOnClickUsingPostBackEvent;

	private string temporaryClientOnClickUsingPostBackEvent;

	private string clientOnClickPostBackConfirmation;

	private string m_contextualGroupCommand;

	private string m_tabCommand;

	private string m_groupCommand;

	private string m_command;

	private string m_commandValueId;

	private string m_ribbonImage16by16;

	private string m_ribbonImage32by32;

	private SPContext m_renderContext;

	private string m_idPrefix;

	private bool m_useShortId;

	private bool hasBeenInitialized;

	/// <summary>Retrieves an empty <see cref="T:System.Web.UI.ControlCollection" /> object. </summary>
	/// <returns>An empty ControlCollection object.</returns>
	public override ControlCollection Controls
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return new ControlCollection(this);
		}
	}

	/// <summary>Sets or retrieves the text label for the menu item.</summary>
	/// <returns>A <see cref="T:System.String" /> that contains the text label.</returns>
	[Category("Appearance")]
	[DefaultValue("")]
	public string Text
	{
		get
		{
			return m_text;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_text = value;
			ViewState["Text"] = value;
		}
	}

	/// <summary>Sets or retrieves a client-side Ecma script that is associated with the text label of the menu item.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the script.</returns>
	[Category("Appearance")]
	[DefaultValue("")]
	public string TextScript
	{
		get
		{
			return m_textScript;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_textScript = value;
			ViewState["TextScript"] = value;
		}
	}

	/// <summary>Sets or retrieves the title for the menu item.</summary>
	/// <returns>A <see cref="T:System.String" /> that contains the title.</returns>
	[Category("Appearance")]
	[DefaultValue("")]
	public string Title
	{
		get
		{
			return m_title;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_title = value;
			ViewState["Title"] = value;
		}
	}

	/// <summary>Sets or retrieves a text description of the menu item.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the description.</returns>
	[Category("Appearance")]
	[DefaultValue("")]
	public string Description
	{
		get
		{
			return m_description;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_description = value;
			ViewState["Description"] = value;
		}
	}

	/// <summary>Sets or retrieves a client-side Ecma script that is associated with the description of the menu item.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the script.</returns>
	[Category("Appearance")]
	[DefaultValue("")]
	public string DescriptionScript
	{
		get
		{
			return m_descriptionScript;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_descriptionScript = value;
			ViewState["DescriptionScript"] = value;
		}
	}

	/// <summary>Sets or retrieves the URL of the image to be displayed on this menu item.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL.</returns>
	[Category("Appearance")]
	[DefaultValue(false)]
	public string ImageUrl
	{
		get
		{
			return m_imageUrl;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_imageUrl = value;
			ViewState["ImageUrl"] = value;
		}
	}

	/// <summary>Sets or retrieves a client-side Ecma script that is associated with the image of the menu item.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the script.</returns>
	[Category("Appearance")]
	[DefaultValue(false)]
	public string ImageScript
	{
		get
		{
			return m_imageScript;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_imageScript = value;
			ViewState["ImageScript"] = value;
		}
	}

	/// <summary>Sets or retrieves the identifier of the menu group of the menu item.</summary>
	/// <returns>An <see cref="T:System.Integer" /> that represents the URL.</returns>
	[Category("Appearance")]
	[DefaultValue(int.MaxValue)]
	public int MenuGroupId
	{
		get
		{
			return m_menuGroupId;
		}
		set
		{
			m_menuGroupId = value;
			ViewState["MenuGroupId"] = value;
		}
	}

	/// <summary>Sets or retrieves the place where the menu item appears in the sequence of menu items.</summary>
	/// <returns>An <see cref="T:System.Integer" /> that represents the place in the sequence.</returns>
	[Category("Appearance")]
	[DefaultValue(int.MaxValue)]
	public int Sequence
	{
		get
		{
			return m_sequence;
		}
		set
		{
			m_sequence = value;
			ViewState["Sequence"] = value;
		}
	}

	/// <summary>Sets or retrieves the client-side Ecma script to execute to determine whether the menu item should be hidden.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the script.</returns>
	[Category("Appearance")]
	[DefaultValue("")]
	public string HiddenScript
	{
		get
		{
			return m_hiddenScript;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_hiddenScript = value;
			ViewState["HiddenScript"] = value;
		}
	}

	/// <summary>Sets or retrieves the client-side Ecma script to execute when the menu entry is clicked. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the script.</returns>
	[Category("Behavior")]
	[DefaultValue("")]
	public string ClientOnClickScript
	{
		get
		{
			return m_clientOnClickScript;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_clientOnClickScript = value;
			ViewState["ClientOnClickScript"] = value;
			m_clientOnClickNavigateUrl = null;
			ViewState["ClientOnClickNavigateUrl"] = null;
			m_clientOnClickScriptContainingPrefixedUrl = null;
			ViewState["ClientOnClickScriptContainingPrefixedUrl"] = null;
			clientOnClickUsingPostBackEvent = null;
		}
	}

	[Category("Behavior")]
	[DefaultValue("")]
	public string ClientOnClickScriptContainingPrefixedUrl
	{
		get
		{
			return m_clientOnClickScriptContainingPrefixedUrl;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			value = SPUtility.ReplaceEmbeddedPrefixedUrlsWithServerRelativeUrls(value, ecmaScriptStringLiteralEncode: true);
			ClientOnClickScript = value;
			m_clientOnClickScriptContainingPrefixedUrl = value;
			ViewState["ClientOnClickScriptContainingPrefixedUrl"] = value;
		}
	}

	/// <summary>Sets or retrieves the URL to open when the menu item is clicked.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL.</returns>
	[Category("Behavior")]
	[DefaultValue("")]
	public string ClientOnClickNavigateUrl
	{
		get
		{
			return m_clientOnClickNavigateUrl;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			value = SPUtility.GetServerRelativeUrlFromPrefixedUrl(value);
			value = value.Replace("'", "\\'");
			if (value.StartsWith("javascript:") || value.StartsWith("%") || value.StartsWith("?"))
			{
				ClientOnClickScript = "window.location = '" + value + "';";
			}
			else
			{
				ClientOnClickScript = "STSNavigate2(event,'" + value + "');";
			}
			m_clientOnClickNavigateUrl = value;
			ViewState["ClientOnClickNavigateUrl"] = value;
		}
	}

	/// <summary>Sets or retrieves the control ID and parameter for the post-back event.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the ID and parameter, separated by a comma.</returns>
	public string ClientOnClickUsingPostBackEvent
	{
		get
		{
			return clientOnClickUsingPostBackEvent;
		}
		set
		{
			if (!hasBeenInitialized)
			{
				temporaryClientOnClickUsingPostBackEvent = value;
				return;
			}
			if (string.IsNullOrEmpty(value))
			{
				throw new ArgumentException("The value for this property cannot be null nor empty.");
			}
			string secondPart = null;
			string text = Menu.SplitTwoWithOneRequired(value, Menu.AttributeListDelimiter, ref secondPart);
			Control control = FindControl(text);
			if (control == null)
			{
				if (text.ToLowerInvariant() == "__page")
				{
					control = Page;
				}
				if (control == null)
				{
					throw new ArgumentException("A control with the specified ID could not be found within the scope of the current naming container.");
				}
			}
			string text2 = string.Empty;
			if (!string.IsNullOrEmpty(ClientOnClickPostBackConfirmation))
			{
				text2 = "if (confirm('" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientOnClickPostBackConfirmation) + "')) " + text2;
			}
			text2 = ((!string.IsNullOrEmpty(secondPart)) ? (text2 + Page.ClientScript.GetPostBackEventReference(control, secondPart)) : (text2 + Page.ClientScript.GetPostBackEventReference(control, string.Empty)));
			ClientOnClickScript = text2;
		}
	}

	/// <summary>Sets or retrieves a confirmation message to display when the <see cref="P:Microsoft.SharePoint.WebControls.MenuItemTemplate.ClientOnClickUsingPostBackEvent" /> property is set.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the confirmation message.</returns>
	public string ClientOnClickPostBackConfirmation
	{
		get
		{
			return clientOnClickPostBackConfirmation;
		}
		set
		{
			clientOnClickPostBackConfirmation = value;
		}
	}

	[Category("Behavior")]
	[DefaultValue("")]
	public string RibbonContextualGroupCommand
	{
		get
		{
			return m_contextualGroupCommand;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_contextualGroupCommand = value;
			ViewState["RibbonContextualGroupCommand"] = value;
		}
	}

	[Category("Behavior")]
	[DefaultValue("")]
	public string RibbonTabCommand
	{
		get
		{
			return m_tabCommand;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_tabCommand = value;
			ViewState["RibbonTabCommand"] = value;
		}
	}

	[Category("Behavior")]
	[DefaultValue("")]
	public string RibbonGroupCommand
	{
		get
		{
			return m_groupCommand;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_groupCommand = value;
			ViewState["RibbonGroupCommand"] = value;
		}
	}

	[Category("Behavior")]
	[DefaultValue("")]
	public string RibbonCommand
	{
		get
		{
			return m_command;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_command = value;
			ViewState["RibbonCommand"] = value;
		}
	}

	[Category("Behavior")]
	[DefaultValue("")]
	public string RibbonCommandValueId
	{
		get
		{
			return m_commandValueId;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_commandValueId = value;
			ViewState["RibbonCommandValueId"] = value;
		}
	}

	[Category("Behavior")]
	[DefaultValue("")]
	public string RibbonImage16by16
	{
		get
		{
			return m_ribbonImage16by16;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_ribbonImage16by16 = value;
			ViewState["RibbonImage16by16"] = value;
		}
	}

	[Category("Behavior")]
	[DefaultValue("")]
	public string RibbonImage32by32
	{
		get
		{
			return m_ribbonImage32by32;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_ribbonImage32by32 = value;
			ViewState["RibbonImage32by32"] = value;
		}
	}

	/// <summary>Gets the collection of attributes in the XML markup of the menu item.</summary>
	/// <returns>An <see cref="T:System.Web.UI.AttributionCollection" /> that represents the collection of attributes.</returns>
	public System.Web.UI.AttributeCollection Attributes
	{
		get
		{
			if (m_attributes == null)
			{
				m_attributes = new System.Web.UI.AttributeCollection(new StateBag(ignoreCase: true));
			}
			return m_attributes;
		}
	}

	public bool ShowOnlyIfUIVersionConfigurationEnabled
	{
		get
		{
			return m_showOnlyIfUIVersionConfigurationEnabled;
		}
		set
		{
			m_showOnlyIfUIVersionConfigurationEnabled = value;
			ViewState["ShowOnlyIfUIVersionConfigurationEnabled"] = value;
		}
	}

	public Guid VisibilityFeatureId
	{
		get
		{
			return m_visibilityFeatureId;
		}
		set
		{
			m_visibilityFeatureId = value;
			ViewState["VisibilityFeatureId"] = value;
		}
	}

	/// <summary>Sets or retrieves the permissions that are required to view the menu item.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that represents the permissions for the menu item.</returns>
	[Category("Behavior")]
	[DefaultValue("SPBasePermissions.EmptyMask")]
	public SPBasePermissions Permissions
	{
		get
		{
			return RightsSensitiveVisibilityHelper.GetPermissions(ViewState, SPBasePermissions.EmptyMask);
		}
		set
		{
			RightsSensitiveVisibilityHelper.SetPermissions(ViewState, value);
		}
	}

	/// <summary>Sets or retrieves the mode of the <see cref="P:Microsoft.SharePoint.WebControls.MenuItemTemplate.Permissions" /> property of the menu item.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Utilities.PermissionMode" /> value that represents the permission mode: either "All" or "Any". The default is "All".</returns>
	[Category("Behavior")]
	[DefaultValue("PermissionMode.All")]
	public PermissionMode PermissionMode
	{
		get
		{
			return RightsSensitiveVisibilityHelper.GetPermissionMode(ViewState, PermissionMode.All);
		}
		set
		{
			RightsSensitiveVisibilityHelper.SetPermissionMode(ViewState, value);
		}
	}

	/// <summary>Sets or retrieves the <see cref="P:Microsoft.SharePoint.WebControls.MenuItemTemplate.Permissions" /> property as a string.</summary>
	/// <returns>A <see cref="T:System.String" /> that contains the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> permission mask that specifies the permissions that are required to view the menu item.</returns>
	[Category("Behavior")]
	[DefaultValue("")]
	public string PermissionsString
	{
		get
		{
			return Permissions.ToString();
		}
		set
		{
			Permissions = SPUtility.ParsePermissions(value);
		}
	}

	/// <summary>Sets or retrieves the context of the permissions that are associated with the menu item.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Utilities.PermissionContext" /> value that represents the permission context: "CurrentFolder", "CurrentItem", "CurrentList", "CurrentSite", or "RootSite". The default is "CurrentSite".</returns>
	[Category("Behavior")]
	[DefaultValue("PermissionContext.CurrentSite")]
	public PermissionContext PermissionContext
	{
		get
		{
			return RightsSensitiveVisibilityHelper.GetPermissionContext(ViewState, PermissionContext.CurrentSite);
		}
		set
		{
			RightsSensitiveVisibilityHelper.SetPermissionContext(ViewState, value);
		}
	}

	/// <summary>Sets or retrieves the page mode that is required to view the menu item.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Utilities.PageModes" /> value that represents the required page mode: "All", "Design", or "Normal". The default is "All".</returns>
	[Category("Behavior")]
	[DefaultValue("PageModes.All")]
	public PageModes PageModes
	{
		get
		{
			return RightsSensitiveVisibilityHelper.GetPageModes(ViewState, PageModes.All);
		}
		set
		{
			RightsSensitiveVisibilityHelper.SetPageModes(ViewState, value);
		}
	}

	/// <summary>Sets or retrieves the authentication that is required to view the menu item.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Utilities.AuthenticationRestrictions" /> value that represents the required authentication: "AllUsers", "AnonymousUsersOnly", or "AuthenticatedUsersOnly". The default is "AllUsers".</returns>
	[Category("Behavior")]
	[DefaultValue("AuthenticationRestrictions.AllUsers")]
	public AuthenticationRestrictions AuthenticationRestrictions
	{
		get
		{
			return RightsSensitiveVisibilityHelper.GetAuthenticationRestrictions(ViewState, AuthenticationRestrictions.AllUsers);
		}
		set
		{
			RightsSensitiveVisibilityHelper.SetAuthenticationRestrictions(ViewState, value);
		}
	}

	/// <summary>Sets or retrieves the list of features that must be active in the current site to view the menu item.</summary>
	/// <returns>A <see cref="T:System.String" /> that contains the features, separated by commas.</returns>
	[Category("Behavior")]
	[DefaultValue(null)]
	public string RequiredFeatures
	{
		get
		{
			return RightsSensitiveVisibilityHelper.GetRequiredFeatures(ViewState, null);
		}
		set
		{
			RightsSensitiveVisibilityHelper.SetRequiredFeatures(ViewState, value);
		}
	}

	/// <summary>Sets or retrieves the list of query string parameters to be added to the <see cref="P:Microsoft.SharePoint.WebControls.MenuItemTemplate.ClientOnClickNavigateUrl" /> property of the menu item.</summary>
	/// <returns>A <see cref="T:System.String" /> that contains the parameters, separated by commas.</returns>
	[Category("Behavior")]
	[DefaultValue(null)]
	public string QueryStringParametersToInclude
	{
		get
		{
			return RightsSensitiveVisibilityHelper.GetQueryStringParametersToInclude(ViewState, null);
		}
		set
		{
			RightsSensitiveVisibilityHelper.SetQueryStringParametersToInclude(ViewState, value);
		}
	}

	private SPContext RenderContext
	{
		get
		{
			if (m_renderContext == null)
			{
				for (Control parent = Parent; parent != null; parent = parent.Parent)
				{
					if (parent is ToolBarMenuButton toolBarMenuButton)
					{
						m_renderContext = toolBarMenuButton.RenderContext;
					}
				}
			}
			return m_renderContext;
		}
	}

	internal bool MenuItemTemplateHidden
	{
		get
		{
			try
			{
				return !RightsSensitiveVisibilityHelper.ShouldBeVisible(PermissionContext, Permissions, PermissionMode, PageModes, AuthenticationRestrictions, RenderContext, null);
			}
			catch (ArgumentException ex)
			{
				ULS.SendTraceTag(6334336u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "RightsSensitiveVisibilityHelper.ShouldBeVisible call fails for MenuItemTemplateHidden: " + ex.ToString());
				return true;
			}
		}
	}

	/// <summary>Sets or retrieves a value that indicates whether the control uses the short version of the control identifier.</summary>
	/// <returns>true to use the short version of the identifier; otherwise, false. The default is false. </returns>
	public bool UseShortId
	{
		get
		{
			return m_useShortId;
		}
		set
		{
			m_useShortId = value;
		}
	}

	/// <summary>Gets the ID of the control.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the unique identifier of the control.</returns>
	public override string ClientID
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (UseShortId)
			{
				if (m_idPrefix == null)
				{
					m_idPrefix = SPUtility.GetNewIdPrefix(Context);
				}
				return SPUtility.GetShortId(m_idPrefix, this);
			}
			return base.ClientID;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.MenuItemTemplate" /> class.</summary>
	public MenuItemTemplate()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.MenuItemTemplate" /> class and uses the specified menu item text.</summary>
	/// <param name="text">A <see cref="T:System.String" /> that represents the menu item text.</param>
	public MenuItemTemplate(string text)
	{
		m_textToInit = text;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.MenuItemTemplate" /> class and uses the specified menu item text and image.</summary>
	/// <param name="text">A <see cref="T:System.String" /> that represents the menu item text.</param>
	/// <param name="imageUrl">A <see cref="T:System.String" /> that represents the URL for the image.</param>
	public MenuItemTemplate(string text, string imageUrl)
	{
		m_textToInit = text;
		m_imageUrlToInit = imageUrl;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.MenuItemTemplate" /> class, uses the specified menu item text and image, and specifies a script to run when the control is clicked.</summary>
	/// <param name="text">A <see cref="T:System.String" /> that represents the menu item text. </param>
	/// <param name="imageUrl">A <see cref="T:System.String" /> that represents the URL for the image.</param>
	/// <param name="clientOnClickScript">A <see cref="T:System.String" /> that represents the script to run.</param>
	public MenuItemTemplate(string text, string imageUrl, string clientOnClickScript)
	{
		m_textToInit = text;
		m_imageUrlToInit = imageUrl;
		m_clientOnClickScriptToInit = clientOnClickScript;
	}

	/// <summary>Sets the <see cref="P:Microsoft.SharePoint.WebControls.MenuItemTemplate.ClientOnClickScript" /> property by using the client-side Ecma script that causes a post back by using the specified server control.</summary>
	/// <param name="control">The server control to process the post back.</param>
	public void ClientOnClickUsingPostBackEventFromControl(Control control)
	{
		if (control == null)
		{
			throw new ArgumentNullException("control");
		}
		ClientOnClickUsingPostBackEvent = control.ID;
	}

	/// <summary>Sets the <see cref="P:Microsoft.SharePoint.WebControls.MenuItemTemplate.ClientOnClickScript" /> property by using the client-side Ecms script that causes a post back by using the specified server control and token-replacement parameter.</summary>
	/// <param name="control">The server control to process the post back.</param>
	/// <param name="argument">The parameter passed to the server control.</param>
	public void ClientOnClickUsingPostBackEventFromControl(Control control, string argument)
	{
		if (control == null)
		{
			throw new ArgumentNullException("control");
		}
		if (argument == null)
		{
			throw new ArgumentNullException("argument");
		}
		ClientOnClickUsingPostBackEvent = control.ID + Menu.AttributeListDelimiter + argument;
	}

	/// <summary>Raises an event when the server control is initialized.</summary>
	/// <param name="eventArgs">An <see cref="T:System.EventArgs" /> object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs eventArgs)
	{
		base.OnInit(eventArgs);
		if (!string.IsNullOrEmpty(m_textToInit))
		{
			Text = m_textToInit;
		}
		if (!string.IsNullOrEmpty(m_imageUrlToInit))
		{
			ImageUrl = m_imageUrlToInit;
		}
		if (!string.IsNullOrEmpty(m_clientOnClickScriptToInit))
		{
			ClientOnClickScript = m_clientOnClickScriptToInit;
		}
		hasBeenInitialized = true;
		if (temporaryClientOnClickUsingPostBackEvent != null)
		{
			ClientOnClickUsingPostBackEvent = temporaryClientOnClickUsingPostBackEvent;
			temporaryClientOnClickUsingPostBackEvent = null;
		}
	}

	/// <summary>Preserves the values of private members by restoring them from view state during post back. </summary>
	/// <param name="savedState">The saved view state. </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void LoadViewState(object savedState)
	{
		base.LoadViewState(savedState);
		m_text = ViewState["Text"] as string;
		if (m_text == null)
		{
			m_text = string.Empty;
		}
		m_textScript = ViewState["TextScript"] as string;
		if (m_textScript == null)
		{
			m_textScript = string.Empty;
		}
		m_title = ViewState["Title"] as string;
		if (m_title == null)
		{
			m_title = string.Empty;
		}
		m_description = ViewState["Description"] as string;
		if (m_description == null)
		{
			m_description = string.Empty;
		}
		m_descriptionScript = ViewState["DescriptionScript"] as string;
		if (m_descriptionScript == null)
		{
			m_descriptionScript = string.Empty;
		}
		m_imageUrl = ViewState["ImageUrl"] as string;
		if (m_imageUrl == null)
		{
			m_imageUrl = string.Empty;
		}
		m_imageScript = ViewState["ImageScript"] as string;
		if (m_imageScript == null)
		{
			m_imageScript = string.Empty;
		}
		m_contextualGroupCommand = ViewState["RibbonContextualGroupCommand"] as string;
		if (m_contextualGroupCommand == null)
		{
			m_contextualGroupCommand = string.Empty;
		}
		m_tabCommand = ViewState["RibbonTabCommand"] as string;
		if (m_tabCommand == null)
		{
			m_tabCommand = string.Empty;
		}
		m_groupCommand = ViewState["RibbonGroupCommand"] as string;
		if (m_groupCommand == null)
		{
			m_groupCommand = string.Empty;
		}
		m_command = ViewState["RibbonCommand"] as string;
		if (m_command == null)
		{
			m_command = string.Empty;
		}
		m_commandValueId = ViewState["RibbonCommandValueId"] as string;
		if (m_commandValueId == null)
		{
			m_commandValueId = string.Empty;
		}
		m_ribbonImage16by16 = ViewState["RibbonImage16by16"] as string;
		if (m_ribbonImage16by16 == null)
		{
			m_ribbonImage16by16 = string.Empty;
		}
		m_ribbonImage32by32 = ViewState["RibbonImage32by32"] as string;
		if (m_ribbonImage32by32 == null)
		{
			m_ribbonImage32by32 = string.Empty;
		}
		m_clientOnClickScript = ViewState["ClientOnClickScript"] as string;
		if (m_clientOnClickScript == null)
		{
			m_clientOnClickScript = string.Empty;
		}
		m_clientOnClickScriptContainingPrefixedUrl = ViewState["ClientOnClickScriptContainingPrefixedUrl"] as string;
		if (m_clientOnClickScriptContainingPrefixedUrl == null)
		{
			m_clientOnClickScriptContainingPrefixedUrl = string.Empty;
		}
		m_clientOnClickNavigateUrl = ViewState["ClientOnClickNavigateUrl"] as string;
		if (m_clientOnClickNavigateUrl == null)
		{
			m_clientOnClickNavigateUrl = string.Empty;
		}
		m_hiddenScript = ViewState["HiddenScript"] as string;
		if (m_hiddenScript == null)
		{
			m_hiddenScript = string.Empty;
		}
		if (ViewState["MenuGroupId"] == null)
		{
			m_menuGroupId = int.MaxValue;
		}
		else
		{
			m_menuGroupId = (int)ViewState["MenuGroupId"];
		}
		if (ViewState["Sequence"] == null)
		{
			m_sequence = int.MaxValue;
		}
		else
		{
			m_sequence = (int)ViewState["Sequence"];
		}
		if (!bool.TryParse(ViewState["ShowOnlyIfUIVersionConfigurationEnabled"] as string, out m_showOnlyIfUIVersionConfigurationEnabled))
		{
			m_showOnlyIfUIVersionConfigurationEnabled = false;
		}
		object obj = ViewState["VisibilityFeatureId"];
		if (obj != null)
		{
			try
			{
				m_visibilityFeatureId = (Guid)obj;
			}
			catch (FormatException)
			{
				m_visibilityFeatureId = Guid.Empty;
			}
			catch (OverflowException)
			{
				m_visibilityFeatureId = Guid.Empty;
			}
		}
		if (ViewState["Attributes"] == null)
		{
			return;
		}
		Dictionary<string, string> dictionary = (Dictionary<string, string>)ViewState["Attributes"];
		foreach (KeyValuePair<string, string> item in dictionary)
		{
			Attributes[item.Key] = item.Value;
		}
	}

	/// <summary>Saves the view state of the control.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override object SaveViewState()
	{
		if (m_attributes != null && m_attributes.Count > 0)
		{
			Dictionary<string, string> dictionary = new Dictionary<string, string>();
			foreach (string key in m_attributes.Keys)
			{
				dictionary.Add(key, m_attributes[key].ToString());
			}
			ViewState["Attributes"] = dictionary;
		}
		return base.SaveViewState();
	}

	/// <summary>Raises an event when the server control is loaded.</summary>
	/// <param name="args">An <see cref="T:System.EventArgs" /> object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs args)
	{
		base.OnLoad(args);
		EnsureChildControls();
	}

	/// <summary>Raises an event after the control is loaded but prior to rendering.</summary>
	/// <param name="args">An <see cref="T:System.EventArgs" /> object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs args)
	{
		base.OnPreRender(args);
		SPContext renderContext = RenderContext;
		SPContext sPContext = ((renderContext == null) ? SPContext.Current : renderContext);
		if (MenuItemTemplateHidden)
		{
			Visible = false;
		}
		if (Visible && !string.IsNullOrEmpty(RibbonCommand) && renderContext.CurrentPageComponent != null && renderContext.CurrentPageComponent is SPToolbarRibbonAdapter)
		{
			((SPListViewWebPartPageComponent)renderContext.CurrentPageComponent).AddMenuItem(this);
		}
		SPWeb web = sPContext.Web;
		if (web == null)
		{
			return;
		}
		if (m_showOnlyIfUIVersionConfigurationEnabled)
		{
			Visible = false;
		}
		if (!(m_visibilityFeatureId != Guid.Empty))
		{
			return;
		}
		bool flag = true;
		List<SPFeatureDefinition> featureGuids = SPElementProvider.GetFeatureGuids(web, null, null);
		foreach (SPFeatureDefinition item in featureGuids)
		{
			if (item.FeatureId.Equals(m_visibilityFeatureId))
			{
				flag = false;
				break;
			}
		}
		if (flag)
		{
			Visible = false;
		}
	}

	/// <summary>Sends the content of the control to the specified <see cref="T:System.Web.UI.HtmlTextWriter" /> object, which writes the content that is rendered on the client.</summary>
	/// <param name="output">The HtmlTextWriter object that receives the server control content.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		output.Write("<ie:menuitem id=\"");
		output.Write(HttpUtility.HtmlEncode(ClientID));
		output.Write("\" type=\"option\"");
		if (!string.IsNullOrEmpty(ImageUrl))
		{
			output.Write(" iconSrc=\"");
			output.Write(SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.UrlPathEncode(ImageUrl, allowHashParameter: false)));
			output.Write('"');
		}
		if (!string.IsNullOrEmpty(ImageScript))
		{
			output.Write(" iconScript=\"");
			output.Write(HttpUtility.HtmlEncode(ImageScript));
			output.Write('"');
		}
		if (!string.IsNullOrEmpty(ClientOnClickScript))
		{
			output.Write(" onMenuClick=\"");
			output.Write(HttpUtility.HtmlEncode(ClientOnClickScript));
			output.Write('"');
		}
		if (!string.IsNullOrEmpty(HiddenScript))
		{
			output.Write(" hidden=\"");
			output.Write(HttpUtility.HtmlEncode(HiddenScript));
			output.Write('"');
		}
		if (!string.IsNullOrEmpty(Text))
		{
			output.Write(" text=\"");
			output.Write(HttpUtility.HtmlEncode(Text));
			output.Write('"');
		}
		if (!string.IsNullOrEmpty(TextScript))
		{
			output.Write(" textScript=\"");
			output.Write(HttpUtility.HtmlEncode(TextScript));
			output.Write('"');
		}
		if (!string.IsNullOrEmpty(Title))
		{
			output.Write(" title=\"");
			output.Write(HttpUtility.HtmlEncode(Title));
			output.Write('"');
		}
		if (!string.IsNullOrEmpty(Description))
		{
			output.Write(" description=\"");
			output.Write(HttpUtility.HtmlEncode(Description));
			output.Write('"');
		}
		if (Page.IsCallback)
		{
			output.Write(" callbackitem=\"true\"");
		}
		if (!string.IsNullOrEmpty(DescriptionScript))
		{
			output.Write(" descriptionScript=\"");
			output.Write(HttpUtility.HtmlEncode(DescriptionScript));
			output.Write('"');
		}
		output.Write(" menuGroupId=\"");
		output.Write(MenuGroupId);
		output.Write("\"");
		if (m_attributes != null && m_attributes.Count > 0)
		{
			foreach (string key in m_attributes.Keys)
			{
				output.Write(SPHttpUtility.NoEncode(key));
				output.Write("=\"");
				string text2 = m_attributes[key];
				if (!string.IsNullOrEmpty(text2))
				{
					output.Write(SPHttpUtility.HtmlEncode(text2));
				}
				output.Write("\"");
			}
		}
		output.Write('>');
		output.WriteLine("</ie:menuitem>");
	}

	/// <summary>Raises an event after the control is loaded but prior to rendering, regardless of permissions settings.</summary>
	/// <param name="arguments">An <see cref="T:System.EventArgs" /> object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void OnPreRenderOverride(EventArgs arguments)
	{
		OnPreRender(arguments);
	}
}
