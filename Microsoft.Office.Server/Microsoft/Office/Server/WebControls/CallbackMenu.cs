using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.WebControls;

/// <summary>Provides a menu control that supports calling back to the server without reloading the whole page.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public abstract class CallbackMenu : WebControl, ICallbackEventHandler
{
	private const string FieldSeparator = "^F^";

	private const string RecordSeparator = "^R^";

	private const string CallbackScriptFunctionName = "PopulateCallbackMenuItems";

	private const string CallbackScriptFileName = "portal.js";

	private const string CallBackRequestFormat = "var originalFormAction = document.forms[0].action;\nfunction FetchCallbackMenuItems(menutemplate)\n{{\n   var template=document.getElementById(menutemplate);\n   if(template == null || (template != null && template.hasChildNodes()))\n   {{\n      return;\n   }}\n   __theFormPostData = '';\n   WebForm_InitCallback();\n   var lastFormAction = document.forms[0].action;\n   document.forms[0].action = originalFormAction;\n   {0:S};\n   document.forms[0].action = lastFormAction;\n}}\n";

	private const string CallBackRequestScriptFunctionName = "FetchCallbackMenuItems";

	private string m_MenuTitle = "";

	private bool m_LargeIconMode;

	private string m_SuffixHtml = string.Empty;

	private string m_ArrowImageUrl = string.Empty;

	private string m_HoverCellActiveCssClass = string.Empty;

	private string m_HoverCellInActiveCssClass = string.Empty;

	private Uri m_HoverArrowImageUrl;

	private bool m_UseDivForMenu;

	private MenuFormat menufmt = MenuFormat.ArrowAlwaysVisible;

	private Microsoft.SharePoint.WebControls.Menu dropdownMenu;

	/// <summary>Specifies the <see cref="T:Microsoft.SharePoint.WebControls.MenuTemplate" /> control that holds the menu template items.</summary>
	protected internal MenuTemplate menuTemplate;

	private string _eventArgument;

	/// <summary>Gets or sets the callback menu title text to be displayed.</summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the callback menu title text.</returns>
	public string MenuTitle
	{
		get
		{
			return m_MenuTitle;
		}
		set
		{
			m_MenuTitle = value;
		}
	}

	/// <summary>Gets or sets the value that indicates whether the callback menu uses the large icon.</summary>
	/// <returns>true, if the large icon is used; otherwise, false. </returns>
	public bool LargeIconMode
	{
		get
		{
			return m_LargeIconMode;
		}
		set
		{
			m_LargeIconMode = value;
		}
	}

	/// <summary>Gets or sets the suffix html that is rendered for the callback menu.</summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the html that is rendered after the callback menu control.</returns>
	public string SuffixHtml
	{
		get
		{
			return m_SuffixHtml;
		}
		set
		{
			m_SuffixHtml = value;
		}
	}

	/// <summary>Gets or sets the URL of the arrow image that is used in the menu items of the callback menu.</summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the URL of the arrow image.</returns>
	public string ArrowImageUrl
	{
		get
		{
			return m_ArrowImageUrl;
		}
		set
		{
			m_ArrowImageUrl = value;
		}
	}

	/// <summary>Gets or sets the Cascading Style Sheet (CSS) class for the hover cell in the active state.
	///
	/// </summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the CSS class that renders the hover cell in the active state.</returns>
	public string HoverCellActiveCssClass
	{
		get
		{
			return m_HoverCellActiveCssClass;
		}
		set
		{
			m_HoverCellActiveCssClass = value;
		}
	}

	/// <summary>Gets or sets the Cascading Style Sheet (CSS) class for the hover cell in the inactive state.
	/// </summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the CSS class that renders the hover cell in the inactive state.</returns>
	public string HoverCellInActiveCssClass
	{
		get
		{
			return m_HoverCellInActiveCssClass;
		}
		set
		{
			m_HoverCellInActiveCssClass = value;
		}
	}

	/// <summary>Gets or sets the URL of the hover arrow image.</summary>
	/// <returns>The <see cref="T:System.Uri" /> object that represents the URL of the hover arrow image.</returns>
	public Uri HoverArrowImageUrl
	{
		get
		{
			return m_HoverArrowImageUrl;
		}
		set
		{
			m_HoverArrowImageUrl = value;
		}
	}

	/// <summary>Gets or sets the value that indicates whether a “div” HTML container is used to wrap the CallbackMenu control.</summary>
	/// <returns>true if a “div” HTML container is used to wrap the CallbackMenu control; otherwise, false.</returns>
	public bool UseDivForMenu
	{
		get
		{
			return m_UseDivForMenu;
		}
		set
		{
			m_UseDivForMenu = value;
		}
	}

	/// <summary>Gets or sets the menu formatting type used to render the callback menu.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.WebControls.MenuFormat" /> object that determines which menu format type to use for rendering the callback menu.</returns>
	public MenuFormat MenuFormat
	{
		get
		{
			return menufmt;
		}
		set
		{
			menufmt = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.WebControls.CallbackMenu" /> class.</summary>
	protected CallbackMenu()
	{
	}

	private string GetCallbackScript(string argument)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("'");
		stringBuilder.Append("^R^");
		stringBuilder.Append(",");
		stringBuilder.Append("^F^");
		stringBuilder.Append(",");
		stringBuilder.Append(dropdownMenu.ClientID);
		stringBuilder.Append(",");
		stringBuilder.Append(menuTemplate.ClientID);
		stringBuilder.Append("'");
		string argument2 = string.Format(CultureInfo.InvariantCulture, "'{0}'", new object[1] { argument });
		string script = string.Format(CultureInfo.InvariantCulture, "var originalFormAction = document.forms[0].action;\nfunction FetchCallbackMenuItems(menutemplate)\n{{\n   var template=document.getElementById(menutemplate);\n   if(template == null || (template != null && template.hasChildNodes()))\n   {{\n      return;\n   }}\n   __theFormPostData = '';\n   WebForm_InitCallback();\n   var lastFormAction = document.forms[0].action;\n   document.forms[0].action = originalFormAction;\n   {0:S};\n   document.forms[0].action = lastFormAction;\n}}\n", new object[1] { Page.ClientScript.GetCallbackEventReference(this, argument2, "PopulateCallbackMenuItems", stringBuilder.ToString()) });
		if (!SPPageContentManager.IsClientScriptBlockRegistered(Page, "CallbackMenuCallbackRequest"))
		{
			SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "CallbackMenuCallbackRequest", script);
		}
		return string.Format(CultureInfo.InvariantCulture, "javascript:{0}('{1}');", new object[2] { "FetchCallbackMenuItems", menuTemplate.ClientID });
	}

	/// <summary> Processes a callback event that targets the callback menu.</summary>
	/// <param name="eventArgument">A <see cref="T:System.String" /> that represents an event argument to pass to the event handler.</param>
	public void RaiseCallbackEvent(string eventArgument)
	{
		_eventArgument = eventArgument;
	}

	/// <summary>Returns the results of a callback event that targets the callback menu.</summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the result of the callback.</returns>
	public string GetCallbackResult()
	{
		return InvokeCallbackEvent(_eventArgument);
	}

	/// <summary>Returns the serialized menu items controls as the value of the callback.</summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the serialized menu items controls.</returns>
	/// <param name="eventArgument">The <see cref="T:System.String" /> object that contains event data.</param>
	protected string InvokeCallbackEvent(string eventArgument)
	{
		ArrayList arrayList = LoadMenuItems();
		checked
		{
			StringBuilder stringBuilder = new StringBuilder(arrayList.Count * 256);
			SerializeMenuItemsRecursive(stringBuilder, arrayList, 0);
			string text = stringBuilder.ToString();
			if (text.EndsWith("^R^", StringComparison.OrdinalIgnoreCase))
			{
				text = text.Substring(0, text.Length - "^R^".Length);
			}
			return text;
		}
	}

	private int SerializeMenuItemsRecursive(StringBuilder sb, ICollection items, int parentGroupNumber)
	{
		int num = parentGroupNumber;
		foreach (Control item in items)
		{
			MenuItemTemplate menuItemTemplate = item as MenuItemTemplate;
			SubMenuTemplate subMenuTemplate = item as SubMenuTemplate;
			if (menuItemTemplate != null)
			{
				sb.Append(menuItemTemplate.ImageUrl);
				sb.Append("^F^");
				sb.Append(menuItemTemplate.Text);
				sb.Append("^F^");
				if (!string.IsNullOrEmpty(menuItemTemplate.ClientOnClickScript))
				{
					sb.Append(menuItemTemplate.ClientOnClickScript);
				}
				else
				{
					sb.Append("window.navigate('" + SPHttpUtility.EcmaScriptStringLiteralEncode(menuItemTemplate.ClientOnClickNavigateUrl) + "')");
				}
				sb.Append("^F^");
				sb.Append(parentGroupNumber);
				sb.Append("^F^");
				sb.Append(string.Empty);
				sb.Append("^F^");
				sb.Append(menuItemTemplate.Description);
				sb.Append("^R^");
			}
			else if (subMenuTemplate != null)
			{
				sb.Append(subMenuTemplate.ImageUrl);
				sb.Append("^F^");
				sb.Append(subMenuTemplate.Text);
				sb.Append("^F^");
				sb.Append(string.Empty);
				sb.Append("^F^");
				sb.Append(parentGroupNumber);
				sb.Append("^F^");
				sb.Append(num = checked(num + 1));
				sb.Append("^F^");
				sb.Append(subMenuTemplate.Description);
				sb.Append("^R^");
				num = SerializeMenuItemsRecursive(sb, subMenuTemplate.Controls, num);
			}
			else if (item is MenuSeparatorTemplate)
			{
				sb.Append(parentGroupNumber);
				sb.Append("^R^");
			}
		}
		return num;
	}

	/// <summary>Provides an abstract method that should be implemented in the inherited classes used to load the menu items.</summary>
	/// <returns>The <see cref="T:System.Collections.ArrayList" /> object that contains the loaded menu items.</returns>
	protected abstract ArrayList LoadMenuItems();

	/// <summary>Raises the <see cref="E:System.Web.UI.Control.Load" /> event.</summary>
	/// <param name="e">The <see cref="T:System.EventArgs" /> object that contains the event data.</param>
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (Visible && !SPPageContentManager.IsClientScriptBlockRegistered(Page, "PopulateCallbackMenuItems"))
		{
			ScriptLink.Register(Page, "portal.js", localizable: false);
		}
		EnsureChildControls();
	}

	/// <summary>Creates the child controls that provide the user interface for the control.</summary>
	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		if (Visible)
		{
			menuTemplate = new MenuTemplate();
			menuTemplate.ID = ID + "MenuTemplate";
			menuTemplate.LargeIconMode = LargeIconMode;
			Controls.Add(menuTemplate);
			dropdownMenu = new Microsoft.SharePoint.WebControls.Menu();
			dropdownMenu.ID = ID + "Menu";
			dropdownMenu.Template = menuTemplate;
			dropdownMenu.MenuFormat = MenuFormat;
			dropdownMenu.PermissionTrimButton = false;
			dropdownMenu.Text = MenuTitle;
			if (!string.IsNullOrEmpty(ArrowImageUrl))
			{
				dropdownMenu.ArrowImageUrl = ArrowImageUrl;
			}
			if (!string.IsNullOrEmpty(HoverCellActiveCssClass))
			{
				dropdownMenu.HoverCellActiveCssClass = HoverCellActiveCssClass;
			}
			if (!string.IsNullOrEmpty(HoverCellInActiveCssClass))
			{
				dropdownMenu.HoverCellInActiveCssClass = HoverCellInActiveCssClass;
			}
			dropdownMenu.AccessKey = StringResourceManager.GetString("CallbackMenu_AccessKey_Letter");
			dropdownMenu.SuffixHtml = m_SuffixHtml;
			if (HoverArrowImageUrl != null && !string.IsNullOrEmpty(HoverArrowImageUrl.AbsoluteUri))
			{
				dropdownMenu.HoverArrowImageUrl = HoverArrowImageUrl.AbsoluteUri;
			}
			dropdownMenu.UseDivForMenu = UseDivForMenu;
			Controls.Add(dropdownMenu);
			dropdownMenu.ClientOnClickPreMenuOpen = GetCallbackScript("");
			dropdownMenu.InitializeControlIds(NamingContainer);
			base.ChildControlsCreated = true;
		}
	}
}
