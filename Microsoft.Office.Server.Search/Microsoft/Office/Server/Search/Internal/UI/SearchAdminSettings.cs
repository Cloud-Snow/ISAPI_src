using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SearchAdminSettings : SearchObjectAdminPageBase
{
	internal const int TitleIndex = 1;

	internal const int UrlIndex = 2;

	internal const int DescriptionIndex = 3;

	internal const int LinkTargetIndex = 6;

	internal const int AudienceIndex = 7;

	internal const int MinimalChildLenght = 8;

	protected PageLevelError pageLevelError;

	protected HtmlAnchor levelUpScopeLink;

	protected InputFormTextBox urlTextBox;

	protected InputFormTextBox resultsPageTextBox;

	protected InputFormCheckBox inheritSettings;

	protected InputFormRadioButton customResultsPageButton;

	protected InputFormRadioButton defaultResultsPageButton;

	protected InputFormButtonAtBottom cmdOK;

	protected HtmlGenericControl navigationLinksContainer;

	protected HierarchicalListBox navigationLinks;

	protected Literal pageTitle;

	protected Literal pageHeader;

	private SPWeb _rootWeb;

	private static readonly string ULSLogPrefix = "Search.Internal.UI.SearchAdminSettings::";

	internal static readonly string DescriptionPropertyName = "linkDescription";

	internal static readonly string AudiencePropertyName = "audience";

	internal static readonly string LinkTargetPropertyName = "linkTarget";

	internal static readonly string CreatedPropertyName = "created";

	internal static readonly string ModifiedPropertyName = "modified";

	public bool IsSPFSKU => Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU();

	public SearchAdminSettings()
	{
		_rootWeb = ((SPContext.Current == null || SPContext.Current.Site == null) ? null : SPContext.Current.Site.RootWeb);
	}

	private void Page_PreRender(object sender, EventArgs e)
	{
		if (base.IsPostBack)
		{
			return;
		}
		SPWeb sPWeb = null;
		SearchObjectLevel? pageLevel = _PageLevel;
		if (pageLevel.GetValueOrDefault() == SearchObjectLevel.SPWeb && pageLevel.HasValue)
		{
			sPWeb = SPContext.Current.Web;
			bool flag = Microsoft.Office.Server.Search.Query.UserVerification.IsSiteAuditor(SPContext.Current.Site);
			if (flag)
			{
				levelUpScopeLink.HRef = "enhancedSearch.aspx?level=" + SearchObjectAdminPageBase.LevelParameterValues[SearchObjectLevel.SPSite];
				levelUpScopeLink.InnerText = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EnhancedSearch_LevelUpScopeLink_Text));
				levelUpScopeLink.Visible = true;
			}
			ULS.SendTraceTag(4862925u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "{0}Page_PreRender, SPWeb level, user is site auditor: {1}, page level: {2}", ULSLogPrefix, flag, _PageLevel);
		}
		pageTitle.Text = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EnhancedSearch_PageTitle_Text));
		pageHeader.Text = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EnhancedSearch_PageHeader_Text));
		if (SearchObjectAdminPageBase.IsCentralAdministrationSite(SPContext.Current.Site))
		{
			pageLevelError.ErrorText = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdmin_AdminSite_Warning_Text);
		}
		if (sPWeb != null)
		{
			PopulateNavigationNodes(sPWeb);
			if (!string.IsNullOrEmpty(sPWeb.AllProperties["SRCH_ENH_FTR_URL_WEB"] as string))
			{
				urlTextBox.Text = sPWeb.AllProperties["SRCH_ENH_FTR_URL_WEB"] as string;
			}
			PopulateSharedSearchSettingsControls(sPWeb.GetProperty("SRCH_SB_SET_WEB") as string);
		}
		else if (_rootWeb != null)
		{
			if (!string.IsNullOrEmpty(_rootWeb.AllProperties["SRCH_ENH_FTR_URL_SITE"] as string))
			{
				urlTextBox.Text = _rootWeb.AllProperties["SRCH_ENH_FTR_URL_SITE"] as string;
			}
			else if (!string.IsNullOrEmpty(_rootWeb.AllProperties["SRCH_ENH_FTR_URL"] as string))
			{
				urlTextBox.Text = _rootWeb.AllProperties["SRCH_ENH_FTR_URL"] as string;
			}
			PopulateSharedSearchSettingsControls(_rootWeb.GetProperty("SRCH_SB_SET_SITE") as string);
		}
		else
		{
			ULS.SendTraceTag(4862926u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "{0}Page_PreRender - both current web and root web are null.", ULSLogPrefix);
		}
		cmdOK.Enabled = !base.Site.ReadOnly;
	}

	private void PopulateSharedSearchSettingsControls(string strSettings)
	{
		if (inheritSettings != null && customResultsPageButton != null && defaultResultsPageButton != null && resultsPageTextBox != null)
		{
			SharedSearchBoxSettings sharedSearchBoxSettings = SharedSearchBoxSettings.Deserialize(strSettings) ?? new SharedSearchBoxSettings();
			if (!string.IsNullOrEmpty(sharedSearchBoxSettings.ResultsPageAddress))
			{
				resultsPageTextBox.Text = sharedSearchBoxSettings.ResultsPageAddress;
			}
			if (sharedSearchBoxSettings.ShowNavigation)
			{
				defaultResultsPageButton.Checked = true;
				resultsPageTextBox.Enabled = false;
			}
			else
			{
				customResultsPageButton.Checked = true;
			}
			if (sharedSearchBoxSettings.Inherit)
			{
				inheritSettings.Checked = true;
				customResultsPageButton.Enabled = false;
				defaultResultsPageButton.Enabled = false;
				resultsPageTextBox.Enabled = false;
			}
			base.ClientScript.RegisterClientScriptBlock(GetType(), "__EnhancedSearchScripts__", $"<script language='javascript'>{ScriptToolPart.GetSetDisabledPropertyScript()}</script>");
			inheritSettings.Attributes["onClick"] = string.Format("\r\n                SetDisabledProperty(\"{0};{1}\", this.checked);\r\n                SetDisabledProperty(\"{2}\", this.checked || document.getElementById(\"{1}\").checked);", SPHttpUtility.EcmaScriptStringLiteralEncode(customResultsPageButton.ClientID), SPHttpUtility.EcmaScriptStringLiteralEncode(defaultResultsPageButton.ClientID), SPHttpUtility.EcmaScriptStringLiteralEncode(resultsPageTextBox.ClientID));
			customResultsPageButton.Attributes["onClick"] = $"\r\n                SetDisabledProperty(\"{SPHttpUtility.EcmaScriptStringLiteralEncode(resultsPageTextBox.ClientID)}\", !this.checked);";
			defaultResultsPageButton.Attributes["onClick"] = $"\r\n                SetDisabledProperty(\"{SPHttpUtility.EcmaScriptStringLiteralEncode(resultsPageTextBox.ClientID)}\", this.checked);";
		}
	}

	private void PopulateNavigationNodes(SPWeb web)
	{
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU() || navigationLinksContainer == null)
		{
			return;
		}
		if (navigationLinks == null)
		{
			navigationLinks = new HierarchicalListBox();
		}
		navigationLinks.RegisterType("Root", "Root", "images/itdl.png", "images/itdl.png", childrenAllowed: true, parentRequired: false, canShowHide: false, canDelete: false);
		navigationLinks.RegisterType(NodeTypes.AuthoredLink.ToString(), "Link", "images/link.gif", "images/link.gif", childrenAllowed: false, parentRequired: true, canShowHide: false, canDelete: true);
		navigationLinks.RegisterType(NodeTypes.AuthoredLinkPlain.ToString(), "Link", "images/link.gif", "images/link.gif", childrenAllowed: false, parentRequired: true, canShowHide: false, canDelete: true);
		SiteMapNode searchRootNode = SearchProvisionUtils.SearchRootNode;
		if (searchRootNode != null)
		{
			navigationLinks.AddNode(null, "Root", searchRootNode.Title, searchRootNode.Url, searchRootNode.Title, "Root", "visible");
		}
		else
		{
			navigationLinks.AddNode(null, "Root", "Root", "Root", "Root", "Root", "visible");
		}
		SPNavigationNodeCollection searchNav = base.Web.Navigation.SearchNav;
		foreach (SPNavigationNode item in searchNav)
		{
			string text = item.Title;
			if (text.StartsWith("$Resource", StringComparison.OrdinalIgnoreCase))
			{
				text = Microsoft.Office.Server.Search.WebControls.SearchCommon.ResolveResource(text);
			}
			string target = item.Properties[LinkTargetPropertyName] as string;
			string audience = item.Properties[AudiencePropertyName] as string;
			string description = item.Properties[DescriptionPropertyName] as string;
			DateTime created = (item.Properties.ContainsKey(CreatedPropertyName) ? ((DateTime)item.Properties[CreatedPropertyName]) : DateTime.Now);
			DateTime modified = (item.Properties.ContainsKey(ModifiedPropertyName) ? ((DateTime)item.Properties[ModifiedPropertyName]) : DateTime.Now);
			navigationLinks.AddNode("Root", item.Id.ToString(), text, item.Url, description, NodeTypes.AuthoredLink.ToString(), "visible", target, audience, created, modified, secondaryRoot: false);
		}
		navigationLinks.RegisterCustomInitializationScript("\r\n                    var addHeading = $get(\"addHeading\");\r\n                    if (addHeading != null) {\r\n                        addHeading = addHeading.parentNode;\r\n                        addHeading.parentNode.removeChild(addHeading);\r\n                    }\r\n                    hierarchicalListBox.refreshView();");
		navigationLinksContainer.Controls.Add(navigationLinks);
	}

	protected void OnClickCancel(object sender, EventArgs e)
	{
		SPUtility.Redirect("settings.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current);
	}

	protected void OnClickOK(object sender, EventArgs e)
	{
		if (!Page.IsValid)
		{
			return;
		}
		SPWeb sPWeb = null;
		SearchObjectLevel? pageLevel = _PageLevel;
		if (pageLevel.GetValueOrDefault() == SearchObjectLevel.SPWeb && pageLevel.HasValue)
		{
			sPWeb = SPContext.Current.Web;
		}
		SPWeb sPWeb2 = null;
		if (sPWeb != null)
		{
			UpdateNavigationNodes(sPWeb);
			sPWeb2 = sPWeb;
			string text = ((urlTextBox == null || urlTextBox.Text == null) ? null : TrimUrl(urlTextBox.Text));
			sPWeb.AllProperties["SRCH_ENH_FTR_URL_WEB"] = (string.IsNullOrEmpty(text) ? null : text);
			string value = ModifySharedSearchSettings(sPWeb.GetProperty("SRCH_SB_SET_WEB") as string);
			if (!string.IsNullOrEmpty(value))
			{
				sPWeb.SetProperty("SRCH_SB_SET_WEB", value);
			}
		}
		else if (_rootWeb != null)
		{
			string text2 = TrimUrl(urlTextBox.Text);
			_rootWeb.AllProperties["SRCH_ENH_FTR_URL_SITE"] = (string.IsNullOrEmpty(text2) ? null : text2);
			_rootWeb.AllProperties["SRCH_ENH_FTR_URL"] = (string.IsNullOrEmpty(text2) ? null : text2);
			sPWeb2 = _rootWeb;
			string value = ModifySharedSearchSettings(_rootWeb.GetProperty("SRCH_SB_SET_SITE") as string);
			if (!string.IsNullOrEmpty(value))
			{
				_rootWeb.SetProperty("SRCH_SB_SET_SITE", value);
			}
		}
		if (sPWeb2 != null)
		{
			using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.AddAndCustomizePages))
			{
				sPWeb2.Update();
			}
		}
		SPUtility.Redirect("settings.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current);
	}

	private string ModifySharedSearchSettings(string strSettings)
	{
		if (inheritSettings == null || customResultsPageButton == null || defaultResultsPageButton == null || resultsPageTextBox == null)
		{
			return null;
		}
		SharedSearchBoxSettings sharedSearchBoxSettings = SharedSearchBoxSettings.Deserialize(strSettings) ?? new SharedSearchBoxSettings();
		if (inheritSettings.Checked)
		{
			sharedSearchBoxSettings.Inherit = true;
		}
		else
		{
			sharedSearchBoxSettings.Inherit = false;
			string a = base.Request.Form[customResultsPageButton.NamingContainer.UniqueID + "$" + customResultsPageButton.GroupName];
			if (string.Equals(a, customResultsPageButton.ID))
			{
				sharedSearchBoxSettings.ShowNavigation = false;
				string text = TrimUrl(resultsPageTextBox.Text);
				if (!string.IsNullOrEmpty(text))
				{
					sharedSearchBoxSettings.ResultsPageAddress = text;
				}
			}
			else if (string.Equals(a, defaultResultsPageButton.ID))
			{
				sharedSearchBoxSettings.ShowNavigation = true;
			}
		}
		return sharedSearchBoxSettings.Serialize();
	}

	private void UpdateNavigationNodes(SPWeb web)
	{
		string text = base.Request.Form["nodes"];
		if (string.IsNullOrEmpty(text) || string.Equals(text, "clean"))
		{
			return;
		}
		SimpleTree simpleTree = HierarchicalListBox.DeserializeNodes(text);
		if (simpleTree == null)
		{
			return;
		}
		string[][][] children = simpleTree.GetChildren();
		SPNavigation navigation = web.Navigation;
		if (navigation == null)
		{
			return;
		}
		Dictionary<int, SPNavigationNode> dictionary = new Dictionary<int, SPNavigationNode>();
		SPNavigationNodeCollection searchNav = navigation.SearchNav;
		if (searchNav != null)
		{
			foreach (SPNavigationNode item in searchNav)
			{
				if (item != null)
				{
					dictionary.Add(item.Id, item);
				}
			}
		}
		CreateAndUpdateNavigationNodesAccordingToNewSettings(children, dictionary, navigation, searchNav);
		RemoveDeletedNodes(dictionary, navigation);
	}

	internal static void RemoveDeletedNodes(Dictionary<int, SPNavigationNode> oldNodes, SPNavigation navigation)
	{
		foreach (SPNavigationNode item in oldNodes.Values.Select((SPNavigationNode toDelete) => navigation.GetNodeById(toDelete.Id)))
		{
			item?.Delete();
		}
	}

	internal static void CreateAndUpdateNavigationNodesAccordingToNewSettings(string[][][] children, Dictionary<int, SPNavigationNode> oldNodes, SPNavigation navigation, SPNavigationNodeCollection childrenInDB)
	{
		if (children == null || children.Length <= 0)
		{
			return;
		}
		string[][] array = children[0];
		foreach (string[] array2 in array)
		{
			int result;
			SPNavigationNode value;
			if (array2.Length < 8)
			{
				ULS.SendTraceTag(4862927u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "{1}Navigation child has less then {2} properties ({0}).", array2.Length, ULSLogPrefix, 8);
			}
			else if (int.TryParse(array2[0], out result) && oldNodes.TryGetValue(result, out value))
			{
				oldNodes.Remove(result);
				value = navigation.GetNodeById(value.Id);
				UpdateNodeWithNewSettings(value, array2, childrenInDB);
				value.MoveToLast(childrenInDB);
			}
			else
			{
				childrenInDB = CreateNewNavigationNode(array2, navigation, childrenInDB);
			}
		}
	}

	internal static SPNavigationNodeCollection CreateNewNavigationNode(string[] child, SPNavigation navigation, SPNavigationNodeCollection childrenInDB)
	{
		SPNavigationNode sPNavigationNode = new SPNavigationNode(child[1], child[2], isExternal: true);
		navigation.AddToSearchNav(sPNavigationNode);
		sPNavigationNode.Properties.Add(CreatedPropertyName, DateTime.Now);
		if (!string.IsNullOrEmpty(child[3]))
		{
			sPNavigationNode.Properties.Add(DescriptionPropertyName, child[3]);
		}
		if (!string.IsNullOrEmpty(child[6]))
		{
			sPNavigationNode.Properties.Add(LinkTargetPropertyName, child[6]);
		}
		if (!string.IsNullOrEmpty(child[7]))
		{
			sPNavigationNode.Properties.Add(AudiencePropertyName, child[7].ToString(CultureInfo.InvariantCulture));
		}
		childrenInDB = navigation.SearchNav;
		sPNavigationNode.Update();
		return childrenInDB;
	}

	internal static void UpdateNodeWithNewSettings(SPNavigationNode curNode, string[] child, SPNavigationNodeCollection childrenInDB)
	{
		if (curNode != null && curNode.Properties != null)
		{
			bool flag = false;
			if (!curNode.Title.Equals(child[1], StringComparison.InvariantCulture))
			{
				curNode.Title = child[1];
				flag = true;
			}
			if (!curNode.Url.Equals(child[2], StringComparison.InvariantCulture))
			{
				curNode.Url = child[2];
				flag = true;
			}
			if (curNode.Properties[DescriptionPropertyName] == null || !curNode.Properties[DescriptionPropertyName].ToString().Equals(child[3], StringComparison.InvariantCulture))
			{
				curNode.Properties[DescriptionPropertyName] = child[3];
				flag = true;
			}
			if (curNode.Properties[LinkTargetPropertyName] == null || !curNode.Properties[LinkTargetPropertyName].ToString().Equals(child[6], StringComparison.InvariantCulture))
			{
				curNode.Properties[LinkTargetPropertyName] = child[6];
				flag = true;
			}
			if (curNode.Properties[AudiencePropertyName] == null || !curNode.Properties[AudiencePropertyName].ToString().Equals(child[7].ToString(CultureInfo.InvariantCulture)))
			{
				curNode.Properties[AudiencePropertyName] = child[7].ToString(CultureInfo.InvariantCulture);
				flag = true;
			}
			if (flag)
			{
				curNode.Properties[ModifiedPropertyName] = DateTime.Now;
				curNode.Update();
			}
		}
		else if (curNode.Properties == null)
		{
			ULS.SendTraceTag(4862928u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "{0}Current navigation node's (title: '{1}') properties are null.", ULSLogPrefix, curNode.Title);
		}
	}

	private static string TrimUrl(string url)
	{
		return url.Trim().TrimEnd('/');
	}
}
