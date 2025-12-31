using System;
using System.Collections;
using System.Data;
using System.Linq;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Audience;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Portal.Audience.AdminUI;
using Microsoft.SharePoint.Portal.UserProfiles.AdminUI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ManageLinksControl : QueryResultBase
{
	internal const string ID_BtnNew = "BtnNew";

	internal const string ID_BtnDel = "BtnDel";

	private const string js_ConfirmDeleteRule = "ConfirmDeleteRule";

	private const string strCheckboxName = "CheckedLinks";

	private const string m_linksToDeleteHiddenField = "linksToDelete";

	private linksType linkType;

	private ProfileLinkList profileLinkList;

	protected override void OnInit(object sender, EventArgs e)
	{
		int num = SPRequestParameterUtility.TryGetValue<int?>(HttpContext.Current.Request, "LinksType") ?? 2;
		linkType = (linksType)num;
		UserProfileApplicationProxy currentApplicationProxy = ProfileAdminPage.CurrentApplicationProxy;
		Guid currentPartitionId = ProfileAdminPage.CurrentPartitionId;
		string text = "";
		switch (linkType)
		{
		case linksType.PersonalSites:
			profileLinkList = new PersonalSitesLinksList(currentApplicationProxy, currentPartitionId);
			base.ColumnNumberForEachItem = 3;
			break;
		case linksType.Personalization:
			profileLinkList = new PersonalizationLinksList(currentApplicationProxy, currentPartitionId);
			text = StringResourceManager.GetString(LocStringId.ManageLinks_OwnerColumn_Text);
			base.ColumnNumberForEachItem = 4;
			break;
		case linksType.Published:
			profileLinkList = new PublishedLinksList(currentApplicationProxy, currentPartitionId);
			text = StringResourceManager.GetString(LocStringId.ManageLinks_TypeColumn_Text);
			base.ColumnNumberForEachItem = 4;
			break;
		}
		base.HasOwnQueryContext = true;
		base.UseAlternatingColors = true;
		base.OnlyShowUpUnderPortalSite = true;
		IsAdminContextOnly = true;
		base.FixLayout = false;
		base.ColumnDisplayNames = StringResourceManager.GetString(LocStringId.ManageLinks_UrlColumn_Text) + "; ";
		base.ColumnDisplayNames = base.ColumnDisplayNames + StringResourceManager.GetString(LocStringId.ManageLinks_TitleColumn_Text) + "; ";
		base.ColumnDisplayNames += (string.IsNullOrEmpty(text) ? "" : (text + "; "));
		base.ColumnDisplayNames += StringResourceManager.GetString(LocStringId.ManageLinks_AudiencesColumn_Text);
		base.ColumnURIs = string.Copy(base.ColumnDisplayNames);
		RegisterScript();
		base.OnInit(sender, e);
	}

	protected override void OnLoad(EventArgs e)
	{
		if (Page.IsPostBack)
		{
			if (!SPUtility.ValidateFormDigest())
			{
				throw new SPException(SPResource.GetString("PageSecurityValidationFailed"));
			}
			string value = SPRequestParameterUtility.GetValue<string>(Page.Request, "linksToDelete", SPRequestParameterSource.Form);
			if (value.Length > 0)
			{
				string[] source = value.Split(',');
				long[] itemIds = source.Select((string i) => Convert.ToInt64(i)).ToArray();
				profileLinkList.DeleteListData(itemIds);
			}
		}
		base.OnLoad(e);
	}

	private void RegisterScript()
	{
		SPPageContentManager.RegisterHiddenField(Page, "linksToDelete", "");
		SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "ManageLinksScript", DeleteLinksScript());
	}

	protected override object IssueQuery(string strQuery, int startRowIndex, int endRowIndex)
	{
		DataSet dataSet = new DataSet();
		DataTable listData = profileLinkList.GetListData();
		listData.Columns.Add("Type");
		AudienceManager currentAudienceManager = ProfileAdminPage.CurrentAudienceManager;
		AudienceCollection audiences = currentAudienceManager.Audiences;
		Hashtable typeChoices = profileLinkList.GetTypeChoices();
		foreach (DataRow row in listData.Rows)
		{
			row["Type"] = typeChoices[row["Int1"]];
			row["TargetTo"] = GetAudienceString(row["TargetTo"].ToString(), audiences);
		}
		listData.Columns["Url"].ColumnName = StringResourceManager.GetString(LocStringId.ManageLinks_UrlColumn_Text);
		listData.Columns["Title"].ColumnName = StringResourceManager.GetString(LocStringId.ManageLinks_TitleColumn_Text);
		listData.Columns["Owner"].ColumnName = StringResourceManager.GetString(LocStringId.ManageLinks_OwnerColumn_Text);
		listData.Columns["Type"].ColumnName = StringResourceManager.GetString(LocStringId.ManageLinks_TypeColumn_Text);
		listData.Columns["TargetTo"].ColumnName = StringResourceManager.GetString(LocStringId.ManageLinks_AudiencesColumn_Text);
		listData.Columns["Description"].ColumnName = StringResourceManager.GetString(LocStringId.ManageLinks_DescriptionColumn_Text);
		listData.AcceptChanges();
		dataSet.Tables.Add(listData);
		return dataSet;
	}

	private string GetAudienceString(string audienceUnformatted, AudienceCollection audiences)
	{
		string[] array = audienceUnformatted.Split(';', ',');
		string text = "";
		checked
		{
			for (int i = 0; i < array.Length; i++)
			{
				string text2 = array[i].Trim();
				if (text2 != "")
				{
					Microsoft.Office.Server.Audience.Audience audienceByGUIDString = Microsoft.SharePoint.Portal.Audience.AdminUI.Utilities.GetAudienceByGUIDString(audiences, text2, throwIfDNE: false);
					if (audienceByGUIDString != null)
					{
						text = text + audienceByGUIDString.AudienceName + ", ";
					}
				}
			}
			if (text.Length > 0)
			{
				text = text.Remove(text.Length - 2);
			}
			return text;
		}
	}

	protected override string GenerateHtmlForItemIcon(DataRow oneDataRow, int iIndexOfItemInDataSet, int iIndexOfItemInGroup, string strElemIDPrefix)
	{
		string columnName = StringResourceManager.GetString(LocStringId.ManageLinks_DescriptionColumn_Text);
		string text = "<input align=middle type=checkbox value=\"" + oneDataRow["ItemId"].ToString() + "\" name=\"" + HttpEncodingUtility.HtmlAttributeEncode(oneDataRow[columnName].ToString()) + " onclick=\"\" id=\"CheckedLinks" + HttpEncodingUtility.HtmlAttributeEncode(oneDataRow[columnName].ToString()) + "\">";
		int num = (int)linkType;
		string text2 = "EditLink.aspx?" + SPHttpUtility.UrlKeyValueEncode("LinksType", num.ToString());
		string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ApplicationID");
		text2 = text2 + "&" + SPHttpUtility.UrlKeyValueEncode("ApplicationID", value);
		text2 = text2 + "&" + SPHttpUtility.UrlKeyValueEncode("ID", oneDataRow["ItemId"].ToString());
		string text3 = "<a href=\"" + text2 + "\"><img alt=\"" + StringResourceManager.GetString(LocStringId.ManageLinks_EditLink_Caption) + "\" border=0 src=\"" + ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "edit.gif") + "\"></a>";
		return text + text3;
	}

	internal override void PreRenderManagementControl()
	{
		int num = (int)linkType;
		string text = SPHttpUtility.UrlKeyValueEncode("LinksType", num.ToString());
		string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ApplicationID");
		text = text + "&" + SPHttpUtility.UrlKeyValueEncode("ApplicationID", value);
		ToolBarButton toolBarButton = new ToolBarButton();
		toolBarButton.ID = "BtnNew";
		toolBarButton.Text = StringResourceManager.GetString(LocStringId.ManageLinks_NewLink_Caption);
		toolBarButton.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "newitem.gif");
		toolBarButton.NavigateUrl = "EditLink.aspx?" + text;
		ToolBarButton toolBarButton2 = new ToolBarButton();
		toolBarButton2.ID = "BtnDel";
		toolBarButton2.Text = StringResourceManager.GetString(LocStringId.ManageLinks_DeleteLink_Caption);
		toolBarButton2.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "delitem.gif");
		toolBarButton2.AllowScriptInUrl = true;
		toolBarButton2.NavigateUrl = "javascript:DeleteLinks();";
		m_ctrlManagementToolBar.Controls.Add(toolBarButton);
		m_ctrlManagementToolBar.Controls.Add(new ToolBarSeparator());
		m_ctrlManagementToolBar.Controls.Add(toolBarButton2);
		ToolBarCenterSpace ctrl = new ToolBarCenterSpace();
		AddControlToManagementControl(ctrl);
		Control[] rgCtrls = CreateToolBarButtonForPagingControls();
		AddControlsToManagementControl(rgCtrls);
	}

	private string DeleteLinksScript()
	{
		return "\r\n                function DeleteLinks()\r\n                {\r\n                    cbAll = document.forms[0];\r\n\r\n                    if (cbAll == null) {\r\n                        return;\r\n                    }\r\n\r\n                    var count = 0;\r\n                    var value = '';\r\n                    if (!cbAll.length) {\r\n                        if ((cbAll.type=='checkbox') && (cbAll.checked)) {\r\n                            count++;\r\n                            value = cbAll.value;\r\n                        }\r\n                    }\r\n                    else {\r\n                        for (var i = 0; i < cbAll.length; i++) {\r\n                            if ((cbAll[i].type=='checkbox') && (cbAll[i] != null) && (cbAll[i].checked)) {\r\n                                if (value == '') {\r\n                                    value = cbAll[i].value;\r\n                                }\r\n                                else {\r\n                                    value = value + ',' + cbAll[i].value;\r\n                                }\r\n                                count++;\r\n                            }\r\n                        }\r\n                    }\r\n\r\n                    var rv = false;\r\n                    if (count == 1)\r\n                        rv = confirm(\"" + StringResourceManager.GetString(LocStringId.ManageLinks_DeleteLinkConfirm_Text) + "\");                \r\n                    else if (count > 1)\r\n                        rv = confirm(\"" + StringResourceManager.GetString(LocStringId.ManageLinks_DeleteMultipleLinksConfirm_Text) + "\");                \r\n                    else if (count == 0)\r\n                        rv = false;\r\n\r\n                    if (rv) {\r\n                        document.forms[0].elements['linksToDelete'].value = value;\r\n                        document.forms[0].submit();\r\n                    }\r\n                }\r\n                ";
	}

	public ManageLinksControl()
	{
	}
}
