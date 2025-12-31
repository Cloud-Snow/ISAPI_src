using System;
using System.Collections.Generic;
using System.Text;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

internal abstract class SiteDocumentSelector : WebControl
{
	protected class SiteButtons : ITemplate
	{
		private SiteDocumentSelector m_selector;

		private List<Control> m_controls = new List<Control>();

		private Control m_more;

		internal List<Control> Tabs => m_controls;

		internal SiteButtons(SiteDocumentSelector selector)
		{
			m_selector = selector;
		}

		void ITemplate.InstantiateIn(Control container)
		{
			if (m_selector.m_siteDocsContainer.UserControlledNavigation && m_more != null)
			{
				container.Controls.Add(m_more);
			}
			foreach (Control control in m_controls)
			{
				container.Controls.Add(control);
			}
			if (!m_selector.m_siteDocsContainer.UserControlledNavigation && m_more != null)
			{
				container.Controls.Add(m_more);
			}
		}

		internal void SetMoreTab(Control control)
		{
			m_more = control;
		}

		internal void AddTab(Control control)
		{
			m_controls.Add(control);
		}
	}

	private Control m_frame;

	private Control m_siteDocInfo;

	private readonly string k_strUrlRelative;

	private SiteButtons m_siteButtons;

	private PlaceHolder m_menuTemplates;

	private Microsoft.SharePoint.WebControls.Menu m_forceSelectControl;

	protected IPersonalPage m_objPersonalPage;

	protected TextUriPair m_forceSelectTab;

	protected Microsoft.SharePoint.WebControls.Menu m_moreMenu;

	protected SiteDocumentsAddControl m_adder;

	protected SiteDocuments m_siteDocsContainer;

	protected List<SerializableTab> m_lstHarvested = new List<SerializableTab>();

	protected List<SerializableTab> m_lstUserChoice = new List<SerializableTab>();

	protected List<SerializableTab> m_lstHiddenUserChoice = new List<SerializableTab>();

	private string m_SelectItemScriptName;

	private int m_tabCount;

	protected List<Control> Tabs => m_siteButtons.Tabs;

	protected string ClientTabListName => "SiteDocTabList_" + ClientID;

	protected string SelectItemScriptName
	{
		get
		{
			if (m_SelectItemScriptName == null)
			{
				m_SelectItemScriptName = "MembershipWebsSelectTab" + Guid.NewGuid().ToString("N");
			}
			return m_SelectItemScriptName;
		}
	}

	internal string GetScriptToDisplayFirstTab
	{
		get
		{
			if (m_siteDocsContainer.ShowMemberships && m_objPersonalPage.PersonalWeb != null)
			{
				return "return " + SelectItemScriptName + "(document.getElementById('%ID%'), null, null, 1);";
			}
			return "return " + ClientTabListName + ".displayTab(0);";
		}
	}

	internal int TabCount
	{
		get
		{
			return m_tabCount;
		}
		set
		{
			m_tabCount = value;
		}
	}

	internal SiteDocumentSelector(SiteDocumentsAddControl adder, Control siteDocInfo, Control frame, SiteDocuments siteDocsContainer, IPersonalPage objPage)
	{
		m_frame = frame;
		m_adder = adder;
		m_siteDocInfo = siteDocInfo;
		m_siteDocsContainer = siteDocsContainer;
		k_strUrlRelative = "/" + m_siteDocsContainer.AppendUrl.TrimStart('/');
		m_objPersonalPage = objPage;
		if (objPage != null)
		{
			if (objPage.Profile != null)
			{
				string text = k_strUrlRelative;
				k_strUrlRelative = text + "?" + SPHttpUtility.UrlKeyValueEncode("ShowTasks", siteDocsContainer.ShowTasks ? "1" : "0") + "&" + SPHttpUtility.UrlKeyValueEncode("AccountName", (string)objPage.Profile["AccountName"].Value);
			}
			else
			{
				siteDocsContainer.Hidden = true;
				try
				{
					UserProfile userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
					ULS.SendTraceTag(1680880488u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "objPage.Profile was null. Current user is " + (string)userProfile["AccountName"].Value);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1680880489u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "objPage.Profile was null. Error retrieving current user: " + ex.ToString());
				}
			}
		}
		if (adder != null)
		{
			adder.Selector = this;
		}
	}

	protected string GetNavigateUrl(Uri uri)
	{
		return PersonalSpaceGlobal.EnsureNoTrailingSlash(uri.AbsoluteUri) + k_strUrlRelative;
	}

	protected void AddMenuTemplate(MenuTemplate menuTemplate)
	{
		m_menuTemplates.Controls.Add(menuTemplate);
	}

	protected Microsoft.SharePoint.WebControls.Menu AddTab(MenuTemplate menuTemplate, TextUriPair pair)
	{
		string text = pair.Text;
		if (text.Length > m_siteDocsContainer.NumberOfCharactersBeforeEllipses)
		{
			text = SPStringUtility.SubstringSurrogateAware(pair.Text, 0, m_siteDocsContainer.NumberOfCharactersBeforeEllipses);
			text += StringResourceManager.GetString(LocStringId.MyDocuments_Ellipses_Text);
		}
		Microsoft.SharePoint.WebControls.Menu menu = new Microsoft.SharePoint.WebControls.Menu(text);
		menu.MenuFormat = MenuFormat.ArrowSplitButton;
		menu.MenuAlignment = MenuAlignment.Left;
		menu.HoverCellActiveCssClass = "ms-menubuttonactivehover";
		menu.HoverCellInActiveCssClass = "ms-menubuttoninactivehover";
		menu.Template = menuTemplate;
		m_siteButtons.AddTab(menu);
		if (m_forceSelectTab.uri.Equals(pair.uri) && m_forceSelectTab.Text.Equals(pair.Text, StringComparison.Ordinal))
		{
			m_forceSelectControl = menu;
		}
		menu.PermissionTrimButton = false;
		if (!pair.IsPersonalSiteUrl)
		{
			string navigateUrl = GetNavigateUrl(pair.uri);
			menu.ClientOnClickScript = "return " + SelectItemScriptName + "(document.getElementById('%ID%'), '" + SPHttpUtility.EcmaScriptStringLiteralEncode(navigateUrl) + "', null, 2);";
		}
		return menu;
	}

	protected void SetMoreTab(Control control)
	{
		m_siteButtons.SetMoreTab(control);
	}

	protected abstract void GenerateClientScriptToRenderTab(string toolbarID);

	protected void FixUpTabOnClickScript()
	{
		foreach (Control tab in Tabs)
		{
			if (tab is Microsoft.SharePoint.WebControls.Menu menu)
			{
				menu.ClientOnClickScript = menu.ClientOnClickScript.Replace("%ID%", SPHttpUtility.EcmaScriptStringLiteralEncode(menu.ClientID) + "_t");
			}
		}
	}

	internal void NodePushComplete()
	{
		Controls.Add(m_menuTemplates = new PlaceHolder());
		Microsoft.SharePoint.WebControls.ToolBar toolBar = (Microsoft.SharePoint.WebControls.ToolBar)Page.LoadControl("/_controltemplates/ToolBar.ascx");
		toolBar.CssClass = "ms-menutoolbar";
		m_siteButtons = new SiteButtons(this);
		toolBar.Template_Buttons = m_siteButtons;
		SiteButtons siteButtons = (SiteButtons)(toolBar.Template_RightButtons = new SiteButtons(this));
		siteButtons.AddTab(CreateAllSitesButton());
		toolBar.RenderIfEmpty = true;
		Controls.Add(toolBar);
		GenerateClientScript();
		GenerateClientScriptToRenderTab(toolBar.ClientID);
	}

	private Microsoft.SharePoint.WebControls.Menu CreateAllSitesButton()
	{
		MenuTemplate menuTemplate = new MenuTemplate();
		AddMenuTemplate(menuTemplate);
		Microsoft.SharePoint.WebControls.Menu menu = new Microsoft.SharePoint.WebControls.Menu(string.Empty);
		menu.MenuFormat = MenuFormat.ArrowAlwaysVisible;
		menu.MenuAlignment = MenuAlignment.Left;
		menu.Template = menuTemplate;
		menu.HoverCellActiveCssClass = "ms-menubuttonactivehover";
		menu.HoverCellInActiveCssClass = "ms-menubuttoninactivehover";
		PopulateAllSitesMenu(menuTemplate);
		return menu;
	}

	private void PopulateAllSitesMenu(MenuTemplate menuTemplate)
	{
		bool flag = false;
		int num = 0;
		checked
		{
			if (m_siteDocsContainer.ShowMemberships && m_objPersonalPage.PersonalWeb != null)
			{
				MenuItemTemplate menuItemTemplate = new MenuItemTemplate(StringResourceManager.GetString(LocStringId.MultPages_MySite_Label));
				menuItemTemplate.ClientOnClickScript = ClientTabListName + ".displayTab(" + num + ");";
				menuTemplate.Controls.Add(menuItemTemplate);
				num++;
			}
			List<SerializableTab> list = (m_siteDocsContainer.UserControlledNavigation ? m_lstUserChoice : m_lstHarvested);
			foreach (SerializableTab item in list)
			{
				MenuItemTemplate menuItemTemplate2 = new MenuItemTemplate(item.Pair.Text);
				menuItemTemplate2.ClientOnClickScript = ClientTabListName + ".displayTab(" + num + ");";
				menuTemplate.Controls.Add(menuItemTemplate2);
				flag = true;
				num++;
			}
			if (flag)
			{
				menuTemplate.Controls.Add(new MenuSeparatorTemplate());
			}
			TabCount = num;
		}
	}

	internal void SetHarvested(List<SerializableTab> harvestedTabs)
	{
		m_lstHarvested = harvestedTabs;
	}

	internal void SetUserChoice(List<SerializableTab> userTabs, SerializableTab forceSelectTab)
	{
		if (forceSelectTab != null)
		{
			m_forceSelectTab = forceSelectTab.Pair;
		}
		foreach (SerializableTab userTab in userTabs)
		{
			switch (userTab.TabType)
			{
			case TabType.Hide:
				m_lstHiddenUserChoice.Add(userTab);
				break;
			case TabType.Delete:
			case TabType.CreateForm:
				ULS.SendTraceTag(959473764u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Should never find Delete or CreateForm TabTypes in SetUserChoice.");
				break;
			case TabType.UserChoice:
				m_lstUserChoice.Add(userTab);
				break;
			}
		}
	}

	private void GenerateClientScript()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("function " + SelectItemScriptName + "(ctrl, framedURL, menuText, action)\n\r");
		stringBuilder.Append("{\n\r");
		stringBuilder.Append("  frame = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(m_frame.ClientID) + "');\n\r");
		stringBuilder.Append("  frameTable = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(m_frame.ClientID + "Table") + "');\n\r");
		stringBuilder.Append("  if (action == 2 || action == 3) {frame.src = framedURL;} else {frame.src = '" + SiteDocumentFraming.InitialIFrameSrc + "'; frameTable.style.display='none';}\n\r");
		if (m_adder != null)
		{
			stringBuilder.Append("  adder = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(m_adder.ClientID) + "');\n\r");
			stringBuilder.Append("  if (action == 0) {adder.style.display='';} else {adder.style.display='none';}\n\r");
		}
		if (m_siteDocInfo != null)
		{
			stringBuilder.Append("  siteDocInfo = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(m_siteDocInfo.ClientID + "_SiteDocInfo") + "');\n\r");
			stringBuilder.Append("  if (action == 1) {siteDocInfo.style.display='';} else {siteDocInfo.style.display='none';}\n\r");
		}
		stringBuilder.Append("  if (ctrl != null && action != 3) {SiteDocsSelectTab(ctrl);}\n\r");
		stringBuilder.Append("  return false;\n\r");
		stringBuilder.Append("}\n\r");
		SPPageContentManager.RegisterClientScriptBlock(Page, typeof(SiteDocumentSelector), SelectItemScriptName, stringBuilder.ToString());
	}

	protected override void Render(HtmlTextWriter writer)
	{
		base.Render(writer);
	}
}
