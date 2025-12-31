using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Xml.Serialization;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:sharepoint:portal:sitedocumentswebpart")]
public class SiteDocuments : WebPartLoc, IPostBackEventHandler, ICallbackEventHandler
{
	internal const string k_strRadioSelectionValue = "Select";

	private const string k_designTimeText = "\r\n<table id='example' cellpadding=0 cellspacing=0 width='100%'>\r\n <tr>\r\n  <td>\r\n    <table class='ms-menutoolbar' cellpadding='2' cellspacing='0' border='0' id='example2' width='100%'>\r\n     <tr>\r\n      <td id='example3'><div id='example4' class='ms-menubuttoninactivehover' nowrap='nowrap'><a href='#'>{0}</a></div></td>\r\n      <td class=ms-separator>|</td>\r\n      <td class='ms-toolbar' nowrap='true'>\r\n       <table height='100%' cellspacing='0' id='example5' class='ms-vb ms-splitbutton'>\r\n        <tr>\r\n         <td valign='middle' class='ms-splitbuttontext' nowrap='nowrap'><a href='#'>{1}</a></td>\r\n        </tr>\r\n       </table>\r\n      </td>\r\n      <td width='99%' class='ms-toolbar' nowrap><IMG SRC='/_layouts/images/blank.gif' width=1 height=18 alt=''></td>\r\n     </tr>\r\n    </table>\r\n   </td>\r\n  </tr>\r\n  <tr>\r\n   <td width='100%' height='100%'>\r\n    <table width='100%' height='100%'  id='example6'>\r\n     <tr>\r\n      <td class='ms-vb' style='padding-left:4px; padding-right:4px'><a  href='#' target='_top'>{2}</a></td>\r\n     </tr>\r\n     <tr>\r\n      <td>\r\n       <table TOPLEVEL border='0' cellpadding='0' cellspacing='0' width='100%'>\r\n        <tr>\r\n         <td>\r\n          <table border='0' cellpadding='0' cellspacing='0' width='100%'>\r\n           <tr class='ms-WPHeader'>\r\n            <td title='Documents' id='example7' style='width:100%;'><h3 class='ms-standardHeader ms-WPTitle'><nobr><span>{3}</span><span id='example8'></span></nobr></h3></td>\r\n           </tr>\r\n          </table>\r\n         </td>\r\n        </tr>\r\n        <tr>\r\n         <td class='' valign='top'>\r\n          <div WebPartID='00000000-0000-0000-0000-000000000000' HasPers='true' id='example9' width='100%' OnlyForMePart='true' allowDelete='false' style='' >\r\n           <table width='100%'>\r\n            <tr><td class='ms-vb'>{4}</td></tr>\r\n           </table>\r\n          </div>\r\n         </td>\r\n        </tr>\r\n       </table>\r\n      </td>\r\n     </tr>\r\n     <tr>\r\n      <td>\r\n       <div class='ms-PartSpacingVertical'></div>\r\n      </td>\r\n     </tr>\r\n     <tr>\r\n      <td>\r\n       <table TOPLEVEL border='0' cellpadding='0' cellspacing='0' width='100%'>\r\n        <tr>\r\n         <td>\r\n          <table border='0' cellpadding='0' cellspacing='0' width='100%'>\r\n           <tr class='ms-WPHeader'>\r\n            <td title='Documents' id='example7' style='width:100%;'><h3 class='ms-standardHeader ms-WPTitle'><nobr><span>{5}</span><span id='example8'></span></nobr></h3></td>\r\n           </tr>\r\n          </table>\r\n         </td>\r\n        </tr>\r\n        <tr>\r\n         <td class='' valign='top'>\r\n          <div WebPartID='00000000-0000-0000-0000-000000000000' HasPers='true' id='example9' width='100%' OnlyForMePart='true' allowDelete='false' style='' >\r\n           <table width='100%'>\r\n            <tr><td class='ms-vb'>{4}</td></tr>\r\n           </table>\r\n          </div>\r\n         </td>\r\n        </tr>\r\n       </table>\r\n      </td>\r\n     </tr>\r\n    </table>\r\n   </td>\r\n  </tr>\r\n </table>";

	private const int k_showTasksFallBackHeight = 400;

	private const int k_noShowTasksFallBackHeight = 325;

	private string m_eventArgument;

	private SerializableTab m_forceSelectTab;

	private Hashtable m_htMemberships = new Hashtable();

	private bool? m_HasPermissionToEdit;

	private int m_NumCharsBeforeEllipses = 30;

	private int m_NumLinksBeforeMore = 5;

	private bool m_UserControlledNav;

	private bool m_ShowTasks;

	private bool m_ShowMemberships = true;

	private string m_xmlUserTabs;

	private string m_AppendUrl = "_layouts/MyInfo.aspx";

	protected override string DesignTimeHtml => string.Format(CultureInfo.InvariantCulture, "\r\n<table id='example' cellpadding=0 cellspacing=0 width='100%'>\r\n <tr>\r\n  <td>\r\n    <table class='ms-menutoolbar' cellpadding='2' cellspacing='0' border='0' id='example2' width='100%'>\r\n     <tr>\r\n      <td id='example3'><div id='example4' class='ms-menubuttoninactivehover' nowrap='nowrap'><a href='#'>{0}</a></div></td>\r\n      <td class=ms-separator>|</td>\r\n      <td class='ms-toolbar' nowrap='true'>\r\n       <table height='100%' cellspacing='0' id='example5' class='ms-vb ms-splitbutton'>\r\n        <tr>\r\n         <td valign='middle' class='ms-splitbuttontext' nowrap='nowrap'><a href='#'>{1}</a></td>\r\n        </tr>\r\n       </table>\r\n      </td>\r\n      <td width='99%' class='ms-toolbar' nowrap><IMG SRC='/_layouts/images/blank.gif' width=1 height=18 alt=''></td>\r\n     </tr>\r\n    </table>\r\n   </td>\r\n  </tr>\r\n  <tr>\r\n   <td width='100%' height='100%'>\r\n    <table width='100%' height='100%'  id='example6'>\r\n     <tr>\r\n      <td class='ms-vb' style='padding-left:4px; padding-right:4px'><a  href='#' target='_top'>{2}</a></td>\r\n     </tr>\r\n     <tr>\r\n      <td>\r\n       <table TOPLEVEL border='0' cellpadding='0' cellspacing='0' width='100%'>\r\n        <tr>\r\n         <td>\r\n          <table border='0' cellpadding='0' cellspacing='0' width='100%'>\r\n           <tr class='ms-WPHeader'>\r\n            <td title='Documents' id='example7' style='width:100%;'><h3 class='ms-standardHeader ms-WPTitle'><nobr><span>{3}</span><span id='example8'></span></nobr></h3></td>\r\n           </tr>\r\n          </table>\r\n         </td>\r\n        </tr>\r\n        <tr>\r\n         <td class='' valign='top'>\r\n          <div WebPartID='00000000-0000-0000-0000-000000000000' HasPers='true' id='example9' width='100%' OnlyForMePart='true' allowDelete='false' style='' >\r\n           <table width='100%'>\r\n            <tr><td class='ms-vb'>{4}</td></tr>\r\n           </table>\r\n          </div>\r\n         </td>\r\n        </tr>\r\n       </table>\r\n      </td>\r\n     </tr>\r\n     <tr>\r\n      <td>\r\n       <div class='ms-PartSpacingVertical'></div>\r\n      </td>\r\n     </tr>\r\n     <tr>\r\n      <td>\r\n       <table TOPLEVEL border='0' cellpadding='0' cellspacing='0' width='100%'>\r\n        <tr>\r\n         <td>\r\n          <table border='0' cellpadding='0' cellspacing='0' width='100%'>\r\n           <tr class='ms-WPHeader'>\r\n            <td title='Documents' id='example7' style='width:100%;'><h3 class='ms-standardHeader ms-WPTitle'><nobr><span>{5}</span><span id='example8'></span></nobr></h3></td>\r\n           </tr>\r\n          </table>\r\n         </td>\r\n        </tr>\r\n        <tr>\r\n         <td class='' valign='top'>\r\n          <div WebPartID='00000000-0000-0000-0000-000000000000' HasPers='true' id='example9' width='100%' OnlyForMePart='true' allowDelete='false' style='' >\r\n           <table width='100%'>\r\n            <tr><td class='ms-vb'>{4}</td></tr>\r\n           </table>\r\n          </div>\r\n         </td>\r\n        </tr>\r\n       </table>\r\n      </td>\r\n     </tr>\r\n    </table>\r\n   </td>\r\n  </tr>\r\n </table>", StringResourceManager.GetString(LocStringId.MyDocuments_ViewMenu_Text), StringResourceManager.GetString(LocStringId.MultPages_MySite_Label), StringResourceManager.GetString(LocStringId.SiteDocuments_ExampleFindText), StringResourceManager.GetString(LocStringId.MyDocuments_MySiteViewer_Documents), StringResourceManager.GetString(LocStringId.SiteDocuments_ExampleNoItemsText), StringResourceManager.GetString(LocStringId.MyDocuments_MySiteViewer_Tasks));

	internal bool HasPermissionToEdit
	{
		get
		{
			if (!m_HasPermissionToEdit.HasValue)
			{
				if (!(base.WebPartManager is SPWebPartManager sPWebPartManager))
				{
					return false;
				}
				Permissions permissions = sPWebPartManager.GetPermissions(this);
				m_HasPermissionToEdit = permissions == Permissions.AllProperties;
			}
			return m_HasPermissionToEdit.Value;
		}
	}

	[DefaultValue(30)]
	[Resources("Webpart_Property_NumCharsBeforeEllipses_Text", "Webpart_PropertySection_View_Text", "Webpart_Property_NumCharsBeforeEllipses_Description")]
	[WebPartStorage(Storage.Shared)]
	public int NumberOfCharactersBeforeEllipses
	{
		get
		{
			return m_NumCharsBeforeEllipses;
		}
		set
		{
			m_NumCharsBeforeEllipses = ((value <= 0) ? 30 : value);
		}
	}

	[Browsable(false)]
	[DefaultValue(5)]
	[Resources("Webpart_Property_NumTabsBeforeMoreDropdown_Text", "Webpart_PropertySection_View_Text", "Webpart_Property_NumTabsBeforeMoreDropdown_Description")]
	[WebPartStorage(Storage.Shared)]
	public int NumberOfLinksBeforeMoreMenu
	{
		get
		{
			return m_NumLinksBeforeMore;
		}
		set
		{
			m_NumLinksBeforeMore = ((value <= 0) ? 5 : value);
		}
	}

	[Browsable(false)]
	[WebPartStorage(Storage.Shared)]
	public bool UserControlledNavigation
	{
		get
		{
			return m_UserControlledNav;
		}
		set
		{
			m_UserControlledNav = value;
		}
	}

	[Browsable(false)]
	[DefaultValue(false)]
	[WebPartStorage(Storage.Shared)]
	public bool ShowTasks
	{
		get
		{
			return m_ShowTasks;
		}
		set
		{
			m_ShowTasks = value;
		}
	}

	[Browsable(false)]
	[WebPartStorage(Storage.Shared)]
	public bool ShowMemberships
	{
		get
		{
			return m_ShowMemberships;
		}
		set
		{
			m_ShowMemberships = value;
		}
	}

	[Browsable(false)]
	[WebPartStorage(Storage.Personal)]
	public string UserTabs
	{
		get
		{
			return m_xmlUserTabs;
		}
		set
		{
			m_xmlUserTabs = value;
		}
	}

	[DefaultValue("_layouts/MyInfo.aspx")]
	[Resources("Webpart_Property_AppendUrl_Text", "Webpart_PropertySection_URL_Text", "Webpart_Property_AppendUrl_Description")]
	[WebPartStorage(Storage.Shared)]
	public string AppendUrl
	{
		get
		{
			return m_AppendUrl;
		}
		set
		{
			m_AppendUrl = value;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void RaiseCallbackEvent(string eventArgument)
	{
		m_eventArgument = eventArgument;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public string GetCallbackResult()
	{
		if (!m_eventArgument.StartsWith("http://", StringComparison.OrdinalIgnoreCase) && !m_eventArgument.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Exception_mydocuments_cs0));
		}
		Uri uri = SPFarm.Local.AlternateUrlCollections.RebaseUriWithAlternateUri(new Uri(m_eventArgument), SPUrlZone.Default);
		try
		{
			SearchServiceApplicationProxy searchServiceApplicationProxy = null;
			try
			{
				searchServiceApplicationProxy = (SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current);
			}
			catch (SearchServiceNotFoundException ex)
			{
				ULS.SendTraceTag(1667904631u, ULSCat.msoulscat_SPS_People, ULSTraceLevel.High, "SiteDocuments: Search Service not found, {0}", ex.ToString());
			}
			if (searchServiceApplicationProxy != null)
			{
				using FullTextSqlQuery fullTextSqlQuery = new FullTextSqlQuery(searchServiceApplicationProxy);
				string text = PersonalSpaceGlobal.EnsureNoTrailingSlash(uri.AbsoluteUri).Replace("'", "''");
				fullTextSqlQuery.QueryText = "select title from scope() where path = '" + text + "' and (contentclass = 'STS_Site' or contentclass = 'STS_Web')";
				fullTextSqlQuery.ResultTypes = ResultType.RelevantResults;
				ResultTableCollection resultTableCollection = fullTextSqlQuery.Execute();
				_ = string.Empty;
				using ResultTable resultTable = resultTableCollection[ResultType.RelevantResults];
				if (resultTable.Read())
				{
					return (string)resultTable["title"];
				}
			}
		}
		catch (Exception ex2)
		{
			ULS.SendExceptionTag(959473721u, ULSCat.msoulscat_SPS_UserProfiles, ex2);
			return string.Empty;
		}
		return string.Empty;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void RaisePostBackEvent(string eventArgument)
	{
		SerializableTab serializableTab = SerializableTab.DeSerializeTab(eventArgument);
		SerializableTab serializableTab2 = null;
		if (serializableTab.TabType == TabType.CreateForm)
		{
			string[] array = serializableTab.Pair.Text.Split(':');
			if (array.Length == 4)
			{
				string value = SPRequestParameterUtility.GetValue<string>(Page.Request, array[0], SPRequestParameterSource.Form);
				string value2 = SPRequestParameterUtility.GetValue<string>(Page.Request, array[1], SPRequestParameterSource.Form);
				string value3 = SPRequestParameterUtility.GetValue<string>(Page.Request, array[2], SPRequestParameterSource.Form);
				string text = SPRequestParameterUtility.GetValue<string>(Page.Request, array[3], SPRequestParameterSource.Form);
				if (value == "Select")
				{
					serializableTab2 = SerializableTab.DeSerializeTab(value2);
				}
				else
				{
					serializableTab2 = new SerializableTab();
					serializableTab2.TabType = TabType.UserChoice;
					serializableTab2.Pair = new TextUriPair(value3, null);
					if (text.EndsWith("default.aspx", StringComparison.OrdinalIgnoreCase))
					{
						text = text.Substring(0, checked(text.Length - "default.aspx".Length));
					}
					serializableTab2.Pair.uri = SPFarm.Local.AlternateUrlCollections.RebaseUriWithAlternateUri(new Uri(text), ServerApplication.CurrentUrlZone);
				}
			}
		}
		else
		{
			serializableTab2 = serializableTab;
		}
		if (serializableTab2 == null)
		{
			ULS.SendTraceTag(959473761u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Tab was posted back but there is nothing to do.");
			return;
		}
		List<SerializableTab> list = SerializableTab.DeSerializeTabList(m_xmlUserTabs);
		IPersonalPage personalPage = Page as IPersonalPage;
		if (list.Count == 0 && personalPage != null)
		{
			list = GetHarvestedTabs(personalPage);
			while (list.Count > NumberOfLinksBeforeMoreMenu)
			{
				list.RemoveAt(NumberOfLinksBeforeMoreMenu);
			}
		}
		SerializableTab serializableTab3 = null;
		foreach (SerializableTab item in list)
		{
			if (item.Pair.uri == serializableTab2.Pair.uri)
			{
				serializableTab3 = item;
				break;
			}
		}
		if (serializableTab3 != null)
		{
			list.Remove(serializableTab3);
		}
		if (serializableTab2.TabType != TabType.Delete)
		{
			list.Add(serializableTab2);
			if (serializableTab2.TabType == TabType.UserChoice)
			{
				m_forceSelectTab = serializableTab2;
			}
		}
		UserTabs = SerializableTab.SerializeTabList(list);
		base.SaveProperties = true;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(object sender, EventArgs e)
	{
		IPersonalPage personalPage = Page as IPersonalPage;
		if (Hidden)
		{
			return;
		}
		CssRegistration.Register("Themable/portal.css");
		if (personalPage == null && ShowMemberships)
		{
			Controls.Add(new LiteralControl("<a class=ms-vb>" + SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.MyPersonalSpace_InvalidWorkspacesPart_Text)) + "</a>"));
			return;
		}
		int result = 0;
		if (base.Height != null && base.Height.EndsWith("px", StringComparison.OrdinalIgnoreCase))
		{
			string s = base.Height.Substring(0, checked(base.Height.Length - 2));
			if (!int.TryParse(s, out result))
			{
				result = 0;
			}
		}
		int num = (ShowTasks ? 400 : 325);
		if (num < result)
		{
			num = result;
		}
		SiteDocumentFraming siteDocumentFraming = new SiteDocumentFraming(result, num);
		SiteDocumentsAddControl siteDocumentsAddControl = null;
		if (UserControlledNavigation)
		{
			siteDocumentsAddControl = new SiteDocumentsAddControl(this);
		}
		base.UseDefaultStyles = false;
		Controls.Add(new LiteralControl("<table id='" + HttpEncodingUtility.HtmlAttributeEncode(ClientID + "_sitedocswp") + "' cellpadding=0 cellspacing=0 width='100%' height='100%'><tr><td>"));
		bool fEditable = UserControlledNavigation && HasPermissionToEdit;
		SiteDocumentInfo siteDocumentInfo = new SiteDocumentInfo(fEditable);
		SiteDocumentSelector siteDocumentSelector = ((!UserControlledNavigation) ? ((SiteDocumentSelector)new AutomaticSiteDocumentsSelector(siteDocumentsAddControl, siteDocumentInfo, siteDocumentFraming, this, personalPage)) : ((SiteDocumentSelector)new UserControlledSiteDocumentsSelector(siteDocumentsAddControl, siteDocumentInfo, siteDocumentFraming, this, personalPage)));
		Controls.Add(siteDocumentSelector);
		Controls.Add(new LiteralControl("</td></tr>"));
		if (UserControlledNavigation && ShowMemberships && !HasPermissionToEdit)
		{
			Controls.Add(new LiteralControl("<tr><td><div class=\"ms-listdescription ms-vb\">" + SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.MyDocuments_EditInShared_Text)) + "</div></td></tr>"));
		}
		Controls.Add(new LiteralControl("<tr><td width='100%' height='100%'>"));
		Controls.Add(siteDocumentFraming);
		if (siteDocumentsAddControl != null)
		{
			Controls.Add(siteDocumentsAddControl);
		}
		Controls.Add(siteDocumentInfo);
		Controls.Add(new LiteralControl("</td></tr></table>"));
		PopulateSelector(siteDocumentSelector, personalPage);
		if (!m_UserControlledNav && siteDocumentSelector.TabCount <= 0)
		{
			Controls.Clear();
			string format = StringResourceManager.GetString(LocStringId.SiteDocuments_NoDocumentFound_Text);
			format = string.Format(CultureInfo.CurrentCulture, format, new object[1] { (string)personalPage.Profile["PreferredName"].Value });
			Controls.Add(new LiteralControl("<div style=\"padding: 5px;\">" + SPHttpUtility.HtmlEncode(format) + "</div>"));
		}
		if (!Hidden)
		{
			base.OnPreRender(sender, e);
		}
	}

	private void PopulateSelector(SiteDocumentSelector selector, IPersonalPage objPage)
	{
		List<SerializableTab> harvestedTabs = GetHarvestedTabs(objPage);
		if (UserControlledNavigation)
		{
			List<SerializableTab> list = null;
			list = SerializableTab.DeSerializeTabList(m_xmlUserTabs);
			if (list.Count == 0)
			{
				for (int i = 0; i < NumberOfLinksBeforeMoreMenu && i < harvestedTabs.Count; i = checked(i + 1))
				{
					list.Add(harvestedTabs[i]);
				}
			}
			selector.SetUserChoice(list, m_forceSelectTab);
		}
		selector.SetHarvested(harvestedTabs);
		selector.NodePushComplete();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter writer)
	{
		base.Render(writer);
	}

	private SerializableTab TabFromMemberGroup(long memberGroupId)
	{
		MemberGroup memberGroup = (MemberGroup)m_htMemberships[memberGroupId];
		if (memberGroup == null)
		{
			ULS.SendTraceTag(959473763u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "SiteDocuments.TabFromMemberGroup: Tried to add member group that was not in the pre-cached list of all groups, might have been deleted.");
			return null;
		}
		if (memberGroup.Source != MembershipSource.SharePointSite)
		{
			return null;
		}
		Uri uriInit = new Uri(memberGroup.Url);
		SerializableTab serializableTab = new SerializableTab();
		serializableTab.TabType = TabType.UserChoice;
		serializableTab.Pair = new TextUriPair(memberGroup.DisplayName, uriInit);
		return serializableTab;
	}

	private List<SerializableTab> GetHarvestedTabs(IPersonalPage objPage)
	{
		List<SerializableTab> list = new List<SerializableTab>();
		if (objPage == null || !ShowMemberships)
		{
			return list;
		}
		UserProfile profile = objPage.Profile;
		Membership[] array = null;
		try
		{
			array = profile.Memberships.GetItems(MySitePublicWebPartPage.GetEffectivePrivacy(Page), MembershipSortType.Size);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(929593720u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SiteDocuments: Error loading Memberships: {0}.", ex);
		}
		if (array != null)
		{
			Membership[] array2 = array;
			foreach (Membership membership in array2)
			{
				MemberGroup membershipGroup = membership.MembershipGroup;
				m_htMemberships[membershipGroup.Id] = membershipGroup;
				SerializableTab serializableTab = TabFromMemberGroup(membershipGroup.Id);
				if (serializableTab != null)
				{
					list.Add(serializableTab);
				}
			}
		}
		return list;
	}
}
