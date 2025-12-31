using System;
using System.Data;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using System.Xml.Serialization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Guid("8909A391-0F3F-485e-A000-CE2289A39138")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:searchadmindashboardwebpart")]
public sealed class FarmSearchApplicationList : SearchAdminDashboardWebPart
{
	private SPGridView m_searchApplicationList;

	private DataTable m_searchApplicationData;

	private string SearchApplicationName = "SearchApplicationName";

	private string SearchApplicationUrl = "SearchApplicationUrl";

	protected override bool AllowPaging => false;

	protected override bool HasMorePages => false;

	protected override uint TotalPages => 1u;

	protected override void BindContentToTable(int pageNumber, Table contentTable)
	{
		contentTable.Attributes.Add("summary", Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.FarmSearchApplicationsWP_Title));
		int rowIndex = 0;
		TableRow tableRow = CreateTableRow(rowIndex);
		contentTable.Rows.Add(tableRow);
		TableCell tableCell = CreateTableCell();
		tableRow.Cells.Add(tableCell);
		tableCell.ID = ID + "__SearchAdminWebPart_SearchApplicationList";
		m_searchApplicationData = GetSearchApplications();
		InitGridView();
		m_searchApplicationList.DataSource = m_searchApplicationData;
		m_searchApplicationList.DataBind();
		tableCell.Controls.Add(m_searchApplicationList);
	}

	private void InitGridView()
	{
		m_searchApplicationList = new SPGridView();
		m_searchApplicationList.AutoGenerateColumns = false;
		m_searchApplicationList.AllowSorting = false;
		m_searchApplicationList.AllowGrouping = false;
		m_searchApplicationList.EnableViewState = false;
		m_searchApplicationList.EmptyDataText = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FarmSearchApplicationsWP_EmptyList));
		HyperLinkField hyperLinkField = new HyperLinkField();
		hyperLinkField.HeaderText = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FarmSearchApplicationsWP_SSAName);
		hyperLinkField.DataTextField = SearchApplicationName;
		hyperLinkField.DataNavigateUrlFields = new string[1] { SearchApplicationUrl };
		hyperLinkField.HeaderStyle.HorizontalAlign = ((!CultureInfo.CurrentCulture.TextInfo.IsRightToLeft) ? HorizontalAlign.Left : HorizontalAlign.Right);
		hyperLinkField.ItemStyle.HorizontalAlign = ((!CultureInfo.CurrentCulture.TextInfo.IsRightToLeft) ? HorizontalAlign.Left : HorizontalAlign.Right);
		m_searchApplicationList.Columns.Add(hyperLinkField);
	}

	private DataTable GetSearchApplications()
	{
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		dataTable.Columns.Add(new DataColumn(SearchApplicationName, typeof(string)));
		dataTable.Columns.Add(new DataColumn(SearchApplicationUrl, typeof(string)));
		SPFarm local = SPFarm.Local;
		if (null == local)
		{
			throw new InvalidOperationException(SPResource.GetString("NoFarmObject"));
		}
		foreach (SPServiceApplication searchApplication in SearchService.Local.SearchApplications)
		{
			SearchServiceApplication searchServiceApplication = searchApplication as SearchServiceApplication;
			if (searchServiceApplication != null)
			{
				DataRow dataRow = dataTable.NewRow();
				dataRow[SearchApplicationName] = searchServiceApplication.Name;
				dataRow[SearchApplicationUrl] = "/searchadministration.aspx?appid=" + searchServiceApplication.Id.ToString();
				dataTable.Rows.Add(dataRow);
			}
		}
		return dataTable;
	}

	protected override string[] GetHeaders()
	{
		return new string[0];
	}

	protected override int GetColumnSpan()
	{
		return 1;
	}

	public FarmSearchApplicationList()
	{
	}
}
