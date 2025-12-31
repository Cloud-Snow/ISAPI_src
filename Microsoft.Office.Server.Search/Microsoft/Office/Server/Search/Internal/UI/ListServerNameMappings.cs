using System;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ListServerNameMappings : SearchApplicationAdminPageBase, IPostBackEventHandler
{
	protected Literal pageTitle;

	protected Literal pageHeader;

	protected SPGridView mappingGrid;

	protected Microsoft.SharePoint.WebControls.ToolBarButton createToolbarButton;

	protected MenuItemTemplate editMenuItemTemplate;

	protected MenuItemTemplate deleteMenuItemTemplate;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		string text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ListServerNameMappings_PageTitle_Label), new object[1] { base.CurrentSearchApplication.Name }));
		pageTitle.Text = text;
		pageHeader.Text = text;
		editMenuItemTemplate.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ListServerNameMappings_EditMenuItem_Label);
		deleteMenuItemTemplate.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ListServerNameMappings_DeleteMenuItem_Label);
		createToolbarButton.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ListServerNameMappings_CreateToolbarButtton_Label);
		createToolbarButton.ToolTip = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ListServerNameMappings_CreateToolbarButtton_Label);
		if (Page.IsPostBack)
		{
			return;
		}
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		dataTable.Columns.Add(new DataColumn("indexAddress"));
		dataTable.Columns.Add(new DataColumn("displayAddress"));
		dataTable.Columns.Add(new DataColumn("editUrl"));
		dataTable.Columns.Add(new DataColumn("deleteUrl"));
		SearchServiceApplication searchServiceApplication = GetCurrentSearchApplication(cached: false);
		if (searchServiceApplication == null)
		{
			SPUtility.Redirect("error.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current, "ErrorText=" + SPEncode.UrlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchSSPSettings_SSPNotCreated_Error)));
			return;
		}
		Microsoft.Office.Server.Search.Administration.Content content = new Microsoft.Office.Server.Search.Administration.Content(searchServiceApplication);
		string postBackEventReference = base.ClientScript.GetPostBackEventReference(this, "%1");
		foreach (CrawlMapping crawlMapping in content.CrawlMappings)
		{
			DataRow dataRow = dataTable.NewRow();
			dataRow["indexAddress"] = crawlMapping.Source.ToString();
			dataRow["displayAddress"] = crawlMapping.Target.ToString();
			dataRow["editUrl"] = FormatPageUrlWithSSAId("addservernamemappings.aspx?source=" + SPHttpUtility.UrlKeyValueEncode(crawlMapping.Source.ToString()));
			dataRow["deleteUrl"] = postBackEventReference.Replace("%1", "delete;" + SPHttpUtility.EcmaScriptStringLiteralEncode(crawlMapping.Source.ToString()));
			dataTable.Rows.Add(dataRow);
		}
		mappingGrid.DataSource = dataTable;
		mappingGrid.DataBind();
	}

	protected void OnClickNewMapping(object sender, EventArgs e)
	{
		SPUtility.Redirect(FormatPageUrlWithSSAId("addservernamemappings.aspx"), SPRedirectFlags.Static, HttpContext.Current);
	}

	void IPostBackEventHandler.RaisePostBackEvent(string argsString)
	{
		if (!string.IsNullOrEmpty(argsString))
		{
			int num = argsString.IndexOf(';');
			if (num != -1)
			{
				string text = argsString.Substring(0, num);
				string text2 = argsString.Substring(num + 1);
				if (!string.IsNullOrEmpty(text2))
				{
					SearchServiceApplication searchServiceApplication = GetCurrentSearchApplication(cached: false);
					if (searchServiceApplication == null)
					{
						SPUtility.Redirect("error.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current, "ErrorText=" + SPEncode.UrlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchSSPSettings_SSPNotCreated_Error)));
						return;
					}
					Microsoft.Office.Server.Search.Administration.Content content = new Microsoft.Office.Server.Search.Administration.Content(searchServiceApplication);
					CrawlMapping crawlMapping = content.CrawlMappings[new Uri(text2)];
					string text3;
					if ((text3 = text) != null && text3 == "delete")
					{
						crawlMapping.Delete();
					}
				}
			}
		}
		SPUtility.Redirect(FormatPageUrlWithSSAId("listservernamemappings.aspx"), SPRedirectFlags.Static, HttpContext.Current);
	}
}
