using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class CrawlLogCrawlsPage : CrawlLogPageBase
{
	protected Literal pageTitle;

	protected Literal pageHeader;

	protected DropDownList ContentSourceDropDownList;

	protected Label SelectContentSourceLabel;

	protected override void OnLoad(EventArgs e)
	{
		SetActiveToolbar(CrawlLogPageType.CrawlsPage);
		pageTitle.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LogCrawlHistory_Page_Title), new object[1] { base.CurrentSearchApplication.Name }));
		pageHeader.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LogCrawlHistory_Page_Title), new object[1] { base.CurrentSearchApplication.Name }));
		defaultSortExpression = $"{CrawlLog.Strings.CrawlStartTime} {CrawlLog.Strings.SortOrder_Descending}";
		emptyDataText = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LogContentSource_EmptyDataText));
		base.OnLoad(e);
	}

	protected override void OnPreRender(EventArgs e)
	{
		ContentSourceDropDownList.Focus();
		CrawlLog crawlLog = new CrawlLog(base.CurrentSearchApplication);
		SortedList<string, int> contentSourcesByName = crawlLog.GetContentSourcesByName();
		CrawlLogPageBase.InitializeDropDownList(ContentSourceDropDownList, contentSourcesByName, base.ContentSourceId);
		base.OnPreRender(e);
	}

	protected override DataTable GetDataTable()
	{
		DataTable dataTable = new DataTable();
		try
		{
			CrawlLog crawlLog = new CrawlLog(base.CurrentSearchApplication);
			dataTable = crawlLog.GetCrawlHistory(CrawlLog.MaxNumberOfCrawlsToLoad, base.ContentSourceId);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(799379u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CrawlLog.GetCrawlHistory failed on search service application '{0}'. Error message: {1}", base.CurrentSearchApplication.Name, ex.Message);
			throw ex;
		}
		dataTable.Columns.Add(new DataColumn(CrawlLog.Strings.ContentSourceLink, typeof(string)));
		dataTable.Columns.Add(new DataColumn(CrawlLog.Strings.CrawlStartTimeAsString, typeof(string)));
		dataTable.Columns.Add(new DataColumn(CrawlLog.Strings.CrawlEndTimeAsString, typeof(string)));
		dataTable.Columns.Add(new DataColumn(CrawlLog.Strings.CrawlDurationAsString, typeof(string)));
		dataTable.Columns.Add(new DataColumn(CrawlLog.Strings.CrawlTypeAsString, typeof(string)));
		dataTable.Columns.Add(new DataColumn(CrawlLog.Strings.SuccessesAsString, typeof(string)));
		dataTable.Columns.Add(new DataColumn(CrawlLog.Strings.WarningsAsString, typeof(string)));
		dataTable.Columns.Add(new DataColumn(CrawlLog.Strings.ErrorsAsString, typeof(string)));
		dataTable.Columns.Add(new DataColumn(CrawlLog.Strings.TopLevelErrorsAsString, typeof(string)));
		dataTable.Columns.Add(new DataColumn(CrawlLog.Strings.DeletesAsString, typeof(string)));
		dataTable.Columns.Add(new DataColumn(CrawlLog.Strings.NotModifiedAsString, typeof(string)));
		dataTable.Columns.Add(new DataColumn(CrawlLog.Strings.SecurityUpdatesAsString, typeof(string)));
		dataTable.Columns.Add(new DataColumn(CrawlLog.Strings.SecurityErrorsAsString, typeof(string)));
		dataTable.Columns.Add(new DataColumn(CrawlLog.Strings.AverageRepositoryTimeAsString, typeof(string)));
		dataTable.Columns.Add(new DataColumn(CrawlLog.Strings.AverageRepositoryTimeLink, typeof(string)));
		dataTable.Columns.Add(new DataColumn(CrawlLog.Strings.AverageCrawlRateAsString, typeof(string)));
		dataTable.Columns.Add(new DataColumn(CrawlLog.Strings.AverageCrawlRateLink, typeof(string)));
		foreach (DataRow row in dataTable.Rows)
		{
			string uRLExplorerPage = Urls.URLExplorerPage;
			uRLExplorerPage = SearchApplicationAdminPageBase.AddSearchApplicationParameterToUrl(uRLExplorerPage, base.CurrentSearchApplication);
			row[CrawlLog.Strings.ContentSourceLink] = SearchApplicationAdminPageBase.AddParameterToUrl(uRLExplorerPage, UrlParameters.ContentSourceID, row[CrawlLog.Strings.ContentSourceID].ToString());
			DateTime date = (DateTime)row[CrawlLog.Strings.CrawlStartTime];
			DateTime dateTime = SPContext.Current.RegionalSettings.TimeZone.UTCToLocalTime(date);
			row[CrawlLog.Strings.CrawlStartTimeAsString] = dateTime.ToString("g", CultureInfo.CurrentUICulture);
			DateTime dateTime2 = (DateTime)row[CrawlLog.Strings.CrawlEndTime];
			if (dateTime2 == DateTime.MaxValue)
			{
				row[CrawlLog.Strings.CrawlEndTimeAsString] = string.Empty;
			}
			else
			{
				DateTime dateTime3 = SPContext.Current.RegionalSettings.TimeZone.UTCToLocalTime(dateTime2);
				row[CrawlLog.Strings.CrawlEndTimeAsString] = dateTime3.ToString("g", CultureInfo.CurrentUICulture);
			}
			TimeSpan ts = (TimeSpan)row[CrawlLog.Strings.CrawlDuration];
			row[CrawlLog.Strings.CrawlDurationAsString] = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.FormatTimeSpan(ts);
			int num = (int)row[CrawlLog.Strings.CrawlType];
			row[CrawlLog.Strings.CrawlTypeAsString] = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetLocCrawlType(num);
			row[CrawlLog.Strings.SuccessesAsString] = string.Format(CultureInfo.CurrentCulture, CrawlLog.Strings.Format_ColumnNumber, new object[1] { row[CrawlLog.Strings.Successes] });
			row[CrawlLog.Strings.WarningsAsString] = string.Format(CultureInfo.CurrentCulture, CrawlLog.Strings.Format_ColumnNumber, new object[1] { row[CrawlLog.Strings.Warnings] });
			row[CrawlLog.Strings.ErrorsAsString] = string.Format(CultureInfo.CurrentCulture, CrawlLog.Strings.Format_ColumnNumber, new object[1] { row[CrawlLog.Strings.Errors] });
			row[CrawlLog.Strings.DeletesAsString] = string.Format(CultureInfo.CurrentCulture, CrawlLog.Strings.Format_ColumnNumber, new object[1] { row[CrawlLog.Strings.Deletes] });
			row[CrawlLog.Strings.TopLevelErrorsAsString] = string.Format(CultureInfo.CurrentCulture, CrawlLog.Strings.Format_ColumnNumber, new object[1] { row[CrawlLog.Strings.TopLevelErrors] });
			row[CrawlLog.Strings.NotModifiedAsString] = string.Format(CultureInfo.CurrentCulture, CrawlLog.Strings.Format_ColumnNumber, new object[1] { row[CrawlLog.Strings.NotModified] });
			row[CrawlLog.Strings.SecurityUpdatesAsString] = string.Format(CultureInfo.CurrentCulture, CrawlLog.Strings.Format_ColumnNumber, new object[1] { row[CrawlLog.Strings.SecurityUpdates] });
			row[CrawlLog.Strings.SecurityErrorsAsString] = string.Format(CultureInfo.CurrentCulture, CrawlLog.Strings.Format_ColumnNumber, new object[1] { row[CrawlLog.Strings.SecurityErrors] });
			row[CrawlLog.Strings.AverageRepositoryTimeAsString] = string.Format(CultureInfo.CurrentCulture, CrawlLog.Strings.Format_ColumnNumber, new object[1] { row[CrawlLog.Strings.AverageRepositoryTime] });
			string baseUrl = "crawllatency.aspx";
			baseUrl = SearchApplicationAdminPageBase.AddSearchApplicationParameterToUrl(baseUrl, base.CurrentSearchApplication);
			baseUrl = SearchApplicationAdminPageBase.AddParameterToUrl(baseUrl, UrlParameters.ContentSourceID, row[CrawlLog.Strings.ContentSourceID].ToString());
			baseUrl = SearchApplicationAdminPageBase.AddParameterToUrl(baseUrl, UrlParameters.StartTime, HttpUtility.UrlEncode(date.ToString()));
			if (dateTime2 == DateTime.MaxValue)
			{
				dateTime2 = DateTime.UtcNow;
			}
			row[CrawlLog.Strings.AverageRepositoryTimeLink] = SearchApplicationAdminPageBase.AddParameterToUrl(baseUrl, UrlParameters.EndTime, HttpUtility.UrlEncode(dateTime2.ToString()));
			row[CrawlLog.Strings.AverageCrawlRateAsString] = ((num != 8) ? string.Format(CultureInfo.CurrentCulture, CrawlLog.Strings.Format_ColumnNumberWithOneDecimal, new object[1] { row[CrawlLog.Strings.AverageCrawlRate] }) : Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LogCrawlHistory_ContinuousCrawlRate));
			string baseUrl2 = "crawlhealthreports.aspx";
			baseUrl2 = SearchApplicationAdminPageBase.AddSearchApplicationParameterToUrl(baseUrl2, base.CurrentSearchApplication);
			baseUrl2 = SearchApplicationAdminPageBase.AddParameterToUrl(baseUrl2, UrlParameters.StartTime, HttpUtility.UrlEncode(date.ToString()));
			row[CrawlLog.Strings.AverageCrawlRateLink] = SearchApplicationAdminPageBase.AddParameterToUrl(baseUrl2, UrlParameters.EndTime, HttpUtility.UrlEncode(dateTime2.ToString()));
		}
		dataTable.AcceptChanges();
		return dataTable;
	}

	protected override void InitializeGridView(bool isPostBack)
	{
		base.InitializeGridView(isPostBack);
		if (!isPostBack && base.ContentSourceId > -1)
		{
			crawlLogGridView.Columns[0].Visible = false;
		}
	}

	protected void ContentSourceSelectionChanged(object sender, EventArgs args)
	{
		if (ContentSourceDropDownList.SelectedIndex > -1 && ContentSourceDropDownList.SelectedItem != null && int.TryParse(ContentSourceDropDownList.SelectedItem.Value, out var result))
		{
			base.ContentSourceId = result;
		}
	}
}
