using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using System.Xml.Serialization;
using Microsoft.Ceres.AnalysisEngine.Shared.Services;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Internal.UI;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Guid("7CB044CF-46BF-4ebe-B163-5098CA789FBC")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:searchadmindashboardwebpart")]
public sealed class SearchApplicationSystemStatus : SystemStatusBase
{
	private bool AccessedInReadOnlyMode
	{
		get
		{
			SearchServiceApplication currentSearchApplication = SearchApplicationAdminPageBase.GetCurrentSearchApplication(HttpContext.Current.Request, cached: false);
			if (currentSearchApplication == null)
			{
				throw new SearchApplicationNotSelectedException();
			}
			return Microsoft.Office.Server.Search.Query.UserVerification.IsAdminWithReadOnlyAccess(currentSearchApplication);
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		SearchServiceApplication currentSearchApplication = SearchApplicationAdminPageBase.GetCurrentSearchApplication(HttpContext.Current.Request, cached: false);
		if (currentSearchApplication != null && string.IsNullOrWhiteSpace(currentSearchApplication.SearchCenterUrl) && !AccessedInReadOnlyMode)
		{
			string text = "javascript:" + ClientID + "_pdialog('" + SPHttpUtility.EcmaScriptStringLiteralEncode(SearchApplicationAdminPageBase.FormatPageUrl("/_admin/search/searchcentersettings.aspx", currentSearchApplication)) + "');";
			if (Page.Master.FindControl("PlaceHolderMain") is ContentPlaceHolder contentPlaceHolder)
			{
				SPPageStatusSetter sPPageStatusSetter = contentPlaceHolder.FindControl("pageStatus") as SPPageStatusSetter;
				if (sPPageStatusSetter != null && !currentSearchApplication.CloudIndex)
				{
					string arg = "<a href=" + text + ">" + SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Topology_SSA_SearchCenterUrlStatus_Description_Link_Title)) + "</a>";
					sPPageStatusSetter.AddStatus("<strong>" + SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Topology_SSA_SearchCenterUrlStatus_Title)) + "</strong>", string.Format(SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Topology_SSA_SearchCenterUrlStatus_Description)), arg));
				}
				if (sPPageStatusSetter != null && currentSearchApplication.CloudIndex)
				{
					string arg2 = string.Format("<a href=\"{0}\">{1}</a>", "http://go.microsoft.com/fwlink/?LinkId=623828", SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Topology_SSA_SearchCenterCloudStatus_Description_Link_Title)));
					sPPageStatusSetter.AddStatus($"<strong>{SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Topology_SSA_SearchCenterCloudStatus_Title))}</strong>", string.Format(SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Topology_SSA_SearchCenterCloudStatus_Description)), arg2));
				}
			}
		}
		base.OnLoad(e);
	}

	protected override void BindContentToTable(int pageNumber, Table contentTable)
	{
		DateTime utcNow = DateTime.UtcNow;
		HandleCallBackEvent();
		contentTable.Attributes.Add("summary", Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SystemStatusWP_Title));
		DateTime utcNow2 = DateTime.UtcNow;
		SearchServiceApplication currentSearchApplication = SearchApplicationAdminPageBase.GetCurrentSearchApplication(HttpContext.Current.Request, cached: false);
		Microsoft.Office.Server.Search.Administration.Content content = new Microsoft.Office.Server.Search.Administration.Content(currentSearchApplication);
		ULS.SendTraceTag(1684943415u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchAppSystemWebPart: acquire Search Application and Content - {0}.", SearchAdminDashboardWebPart.FormatTimeSpan(DateTime.UtcNow.Subtract(utcNow2)));
		int num = 0;
		utcNow2 = DateTime.UtcNow;
		TableRow tableRow = CreateTableRow(num);
		contentTable.Rows.Add(tableRow);
		TableCell tableCell = CreateTableCell();
		tableRow.Cells.Add(tableCell);
		tableCell.ID = ID + "__S2SearchAdminWebPart_SSAStatus";
		tableCell.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_SSAStatusLabelText);
		TableCell tableCell2 = CreateTableCell();
		tableRow.Cells.Add(tableCell2);
		tableCell2.ID = ID + "_S2SearchAdminWebPart_SSAStatus_Value";
		try
		{
			tableCell2.Text = GetStatusString(currentSearchApplication);
		}
		catch (InvalidOperationException ex)
		{
			SearchAdminDashboardWebPart.LogException(ex);
			tableCell2.Text = SPHttpUtility.HtmlEncode(ex.Message);
			return;
		}
		catch (Exception ex2)
		{
			SearchAdminDashboardWebPart.LogException(ex2);
			SPException ex3 = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ConvertToSPException(ex2, currentSearchApplication);
			if (ex3 == null)
			{
				tableCell2.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_ShowErrorsHeaderText);
			}
			else
			{
				tableCell2.Text = ex3.Message;
			}
		}
		ULS.SendTraceTag(1684943416u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchAppSystemWebPart: SSA Status - {0}.", SearchAdminDashboardWebPart.FormatTimeSpan(DateTime.UtcNow.Subtract(utcNow2)));
		num++;
		utcNow2 = DateTime.UtcNow;
		TableRow tableRow2 = CreateTableRow(num);
		contentTable.Rows.Add(tableRow2);
		TableCell tableCell3 = CreateTableCell();
		tableRow2.Cells.Add(tableCell3);
		tableCell3.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SystemAdminWebPart_BackgroundLabel);
		TableCell tableCell4 = CreateTableCell();
		tableRow2.Cells.Add(tableCell4);
		tableCell4.ID = ID + "_backGroundStatus";
		try
		{
			tableCell4.Text = GetBackgroundStatusString(currentSearchApplication, content);
		}
		catch (Exception ex4)
		{
			SearchAdminDashboardWebPart.LogException(ex4);
			SPException ex5 = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ConvertToSPException(ex4, currentSearchApplication);
			if (ex5 == null)
			{
				tableCell4.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_ShowErrorsHeaderText);
			}
			else
			{
				tableCell4.Text = ex5.Message;
			}
		}
		ULS.SendTraceTag(1684943417u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchAppSystemWebPart: BackGround Status - {0}.", SearchAdminDashboardWebPart.FormatTimeSpan(DateTime.UtcNow.Subtract(utcNow2)));
		num++;
		utcNow2 = DateTime.UtcNow;
		TableRow tableRow3 = CreateTableRow(num);
		contentTable.Rows.Add(tableRow3);
		TableCell tableCell5 = CreateTableCell();
		tableRow3.Cells.Add(tableCell5);
		tableCell5.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.AdminWebPart_CrawlRate);
		TableCell tableCell6 = CreateTableCell();
		tableRow3.Cells.Add(tableCell6);
		tableCell6.ID = ID + "_crawlRate";
		tableCell6.Text = string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.AdminWebPart_ItemsPerSecondFormat), new object[1] { currentSearchApplication.Monitoring.CrawlDocumentsPerSecond });
		ULS.SendTraceTag(1684943457u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchAppSystemWebPart: Crawl Rate - {0}.", SearchAdminDashboardWebPart.FormatTimeSpan(DateTime.UtcNow.Subtract(utcNow2)));
		num++;
		utcNow2 = DateTime.UtcNow;
		TableRow tableRow4 = CreateTableRow(num);
		contentTable.Rows.Add(tableRow4);
		TableCell tableCell7 = CreateTableCell();
		tableRow4.Cells.Add(tableCell7);
		tableCell7.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_ItemsInIndex);
		tableCell7.ID = ID + "_S2AdminWebPart_ItemsInIndex";
		TableCell tableCell8 = CreateTableCell();
		tableCell8.ID = ID + "_ItemsInIndexCount";
		tableRow4.Cells.Add(tableCell8);
		try
		{
			CrawlLog crawlLog = new CrawlLog(currentSearchApplication);
			ulong searchableItems = 0uL;
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				searchableItems = crawlLog.GetDocCountEstimate();
			});
			Label label = new Label();
			label.Text = string.Format(CultureInfo.CurrentCulture, "{0:N0}", new object[1] { searchableItems });
			tableCell8.Controls.Add(label);
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU() && searchableItems > 1800000)
			{
				Image image = new Image();
				image.ImageUrl = SPContext.Current.Web.Url + "/_layouts/images/warn16.gif";
				image.ImageAlign = ImageAlign.Bottom;
				image.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_IndexLimitWarning);
				tableCell8.Controls.Add(image);
			}
		}
		catch (Exception ex6)
		{
			SearchAdminDashboardWebPart.LogException(ex6);
			SPException ex7 = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ConvertToSPException(ex6, currentSearchApplication);
			if (ex7 == null)
			{
				tableCell8.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_ShowErrorsHeaderText);
			}
			else
			{
				tableCell8.Text = ex7.Message;
			}
		}
		ULS.SendTraceTag(1684943458u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchAppSystemWebPart: Items in Index - {0}.", SearchAdminDashboardWebPart.FormatTimeSpan(DateTime.UtcNow.Subtract(utcNow2)));
		num++;
		utcNow2 = DateTime.UtcNow;
		TableRow tableRow5 = CreateTableRow(num);
		contentTable.Rows.Add(tableRow5);
		TableCell tableCell9 = CreateTableCell();
		tableRow5.Cells.Add(tableCell9);
		tableCell9.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.AdminWebPart_QueryRate);
		TableCell tableCell10 = CreateTableCell();
		tableRow5.Cells.Add(tableCell10);
		tableCell10.ID = ID + "_queryRate";
		tableCell10.Text = string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.AdminWebPart_QueriesPerMinuteFormat), new object[1] { currentSearchApplication.Monitoring.QueriesPerMinute });
		ULS.SendTraceTag(1684943459u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchAppSystemWebPart: Query Rate - {0}.", SearchAdminDashboardWebPart.FormatTimeSpan(DateTime.UtcNow.Subtract(utcNow2)));
		num++;
		ULS.SendTraceTag(1684943460u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchAppSystemWebPart: Propogation - {0}.", SearchAdminDashboardWebPart.FormatTimeSpan(DateTime.UtcNow.Subtract(utcNow2)));
		num++;
		utcNow2 = DateTime.UtcNow;
		TableRow tableRow6 = CreateTableRow(num);
		contentTable.Rows.Add(tableRow6);
		TableCell tableCell11 = CreateTableCell();
		tableRow6.Cells.Add(tableCell11);
		tableCell11.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_DefaultContentAccessAccount);
		tableCell11.ID = ID + "_DefaultContentAccessAccount";
		TableCell tableCell12 = CreateTableCell();
		tableRow6.Cells.Add(tableCell12);
		try
		{
			if (!AccessedInReadOnlyMode)
			{
				HtmlAnchor htmlAnchor = new HtmlAnchor();
				htmlAnchor.ID = ID + "_DefaultContentAccessAccountValue";
				string innerText = (htmlAnchor.Title = SPHttpUtility.HtmlEncode((!string.IsNullOrEmpty(content.DefaultGatheringAccount)) ? content.DefaultGatheringAccount : string.Empty));
				htmlAnchor.InnerText = innerText;
				htmlAnchor.HRef = "javascript:" + ClientID + "_pdialog('" + SearchApplicationAdminPageBase.FormatPageUrl("/_admin/search/contentaccessaccount.aspx", currentSearchApplication) + "');";
				tableCell12.Controls.Add(htmlAnchor);
			}
			else
			{
				tableCell12.Text = ((!string.IsNullOrEmpty(content.DefaultGatheringAccount)) ? content.DefaultGatheringAccount : string.Empty);
			}
		}
		catch (Exception ex8)
		{
			SearchAdminDashboardWebPart.LogException(ex8);
			SPException ex9 = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ConvertToSPException(ex8, currentSearchApplication);
			if (ex9 == null)
			{
				tableCell12.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_ShowErrorsHeaderText);
			}
			else
			{
				tableCell12.Text = ex9.Message;
			}
		}
		ULS.SendTraceTag(1684943461u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchAppSystemWebPart: Default Content Access Account - {0}.", SearchAdminDashboardWebPart.FormatTimeSpan(DateTime.UtcNow.Subtract(utcNow2)));
		num++;
		utcNow2 = DateTime.UtcNow;
		TableRow tableRow7 = CreateTableRow(num);
		contentTable.Rows.Add(tableRow7);
		TableCell tableCell13 = CreateTableCell();
		tableRow7.Cells.Add(tableCell13);
		tableCell13.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_ContactEmailAddress);
		tableCell13.ID = ID + "_ContactEmailAddress";
		TableCell tableCell14 = CreateTableCell();
		tableRow7.Cells.Add(tableCell14);
		try
		{
			if (!AccessedInReadOnlyMode)
			{
				HtmlAnchor htmlAnchor2 = new HtmlAnchor();
				htmlAnchor2.ID = ID + "_ContactEmailAddressValue";
				string innerText = (htmlAnchor2.Title = SPHttpUtility.HtmlEncode(SearchService.Service.ContactEmail));
				htmlAnchor2.InnerText = innerText;
				htmlAnchor2.HRef = "javascript:" + ClientID + "_pdialog('" + SearchApplicationAdminPageBase.FormatPageUrl("/_admin/search/searchemail.aspx", currentSearchApplication) + "');";
				tableCell14.Controls.Add(htmlAnchor2);
			}
			else
			{
				tableCell14.Text = SearchService.Service.ContactEmail;
			}
		}
		catch (Exception ex10)
		{
			SearchAdminDashboardWebPart.LogException(ex10);
			SPException ex11 = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ConvertToSPException(ex10, currentSearchApplication);
			if (ex11 == null)
			{
				tableCell14.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_ShowErrorsHeaderText);
			}
			else
			{
				tableCell14.Text = ex11.Message;
			}
		}
		ULS.SendTraceTag(1684943462u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchAppSystemWebPart: Contact Email - {0}.", SearchAdminDashboardWebPart.FormatTimeSpan(DateTime.UtcNow.Subtract(utcNow2)));
		num++;
		utcNow2 = DateTime.UtcNow;
		TableRow tableRow8 = CreateTableRow(num);
		contentTable.Rows.Add(tableRow8);
		TableCell tableCell15 = CreateTableCell();
		tableRow8.Cells.Add(tableCell15);
		tableCell15.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_ProxyServer);
		tableCell15.ID = ID + "_ProxyServer";
		TableCell tableCell16 = CreateTableCell();
		tableRow8.Cells.Add(tableCell16);
		try
		{
			if (!AccessedInReadOnlyMode)
			{
				Uri address = SearchService.Service.WebProxy.Address;
				HtmlAnchor htmlAnchor3 = new HtmlAnchor();
				htmlAnchor3.ID = ID + "_ProxyServerValue";
				string innerText = (htmlAnchor3.Title = ((address != null) ? SPHttpUtility.HtmlEncode(address.ToString()) : Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_None)));
				htmlAnchor3.InnerText = innerText;
				htmlAnchor3.Title = htmlAnchor3.InnerText;
				htmlAnchor3.HRef = "javascript:" + ClientID + "_pdialog('" + SearchApplicationAdminPageBase.FormatPageUrl("/_admin/search/searchproxy.aspx?sa=1", currentSearchApplication) + "');";
				tableCell16.Controls.Add(htmlAnchor3);
			}
			else
			{
				tableCell16.Text = ((SearchService.Service.WebProxy.Address != null) ? SearchService.Service.WebProxy.Address.ToString() : Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_None));
			}
		}
		catch (Exception ex12)
		{
			SearchAdminDashboardWebPart.LogException(ex12);
			SPException ex13 = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ConvertToSPException(ex12, currentSearchApplication);
			if (ex13 == null)
			{
				tableCell16.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_ShowErrorsHeaderText);
			}
			else
			{
				tableCell16.Text = ex13.Message;
			}
		}
		ULS.SendTraceTag(1684943463u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchAppSystemWebPart: Proxy Server - {0}.", SearchAdminDashboardWebPart.FormatTimeSpan(DateTime.UtcNow.Subtract(utcNow2)));
		num++;
		utcNow2 = DateTime.UtcNow;
		TableRow tableRow9 = CreateTableRow(num);
		contentTable.Rows.Add(tableRow9);
		TableCell tableCell17 = CreateTableCell();
		tableRow9.Cells.Add(tableCell17);
		tableCell17.ID = ID + "_S2AdminWebPart_Alerts";
		tableCell17.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_Alerts);
		TableCell tableCell18 = CreateTableCell();
		tableRow9.Cells.Add(tableCell18);
		try
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("<div Id='" + ID + "_AlertsStatus'>");
			if (currentSearchApplication.AlertsEnabled)
			{
				stringBuilder.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_AlertsOn));
			}
			else
			{
				stringBuilder.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_AlertsOff));
			}
			if (!AccessedInReadOnlyMode)
			{
				stringBuilder.Append("&nbsp;&nbsp;");
				stringBuilder.Append("<a Id='" + ID + "_ChangeAlertsStatus' href=\"javascript:");
				if (currentSearchApplication.AlertsEnabled)
				{
					stringBuilder.Append(GetCallBackScript("'AlertsOff'"));
				}
				else
				{
					stringBuilder.Append(GetCallBackScript("'AlertsOn'"));
				}
				stringBuilder.Append("\"");
				stringBuilder.Append(" Title='");
				if (currentSearchApplication.AlertsEnabled)
				{
					stringBuilder.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_DisableAlerts));
				}
				else
				{
					stringBuilder.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_EnableAlerts));
				}
				stringBuilder.Append("'");
				stringBuilder.Append(">");
				if (currentSearchApplication.AlertsEnabled)
				{
					stringBuilder.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_DisableAlerts));
				}
				else
				{
					stringBuilder.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_EnableAlerts));
				}
				stringBuilder.Append("</a>");
			}
			stringBuilder.Append("</div>");
			tableCell18.Controls.Add(new LiteralControl(stringBuilder.ToString()));
		}
		catch (Exception ex14)
		{
			SearchAdminDashboardWebPart.LogException(ex14);
			SPException ex15 = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ConvertToSPException(ex14, currentSearchApplication);
			if (ex15 == null)
			{
				tableCell18.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_ShowErrorsHeaderText);
			}
			else
			{
				tableCell18.Text = ex15.Message;
			}
		}
		ULS.SendTraceTag(1684943467u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchAppSystemWebPart: Alerts - {0}.", SearchAdminDashboardWebPart.FormatTimeSpan(DateTime.UtcNow.Subtract(utcNow2)));
		utcNow2 = DateTime.UtcNow;
		TableRow tableRow10 = CreateTableRow(num);
		contentTable.Rows.Add(tableRow10);
		TableCell tableCell19 = CreateTableCell();
		tableRow10.Cells.Add(tableCell19);
		tableCell19.ID = ID + "_S2AdminWebPart_UsageReporting";
		tableCell19.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_UsageReporting);
		TableCell tableCell20 = CreateTableCell();
		tableRow10.Cells.Add(tableCell20);
		try
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("<div Id='" + ID + "_UsageStatus'>");
			if (currentSearchApplication.QueryLoggingEnabled)
			{
				stringBuilder.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_QueryLoggingOn));
			}
			else
			{
				stringBuilder.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_QueryLoggingOff));
			}
			if (!AccessedInReadOnlyMode)
			{
				stringBuilder.Append("&nbsp;&nbsp;");
				stringBuilder.Append("<a Id='" + ID + "_ChangeUsageStatus' href=\"javascript:");
				if (currentSearchApplication.QueryLoggingEnabled)
				{
					stringBuilder.Append(GetCallBackScript("'UsageOff'"));
				}
				else
				{
					stringBuilder.Append(GetCallBackScript("'UsageOn'"));
				}
				stringBuilder.Append("\"");
				stringBuilder.Append(" Title='");
				if (currentSearchApplication.QueryLoggingEnabled)
				{
					stringBuilder.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_DisableQueryLogging));
				}
				else
				{
					stringBuilder.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_EnableQueryLogging));
				}
				stringBuilder.Append("'");
				stringBuilder.Append(">");
				if (currentSearchApplication.QueryLoggingEnabled)
				{
					stringBuilder.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_DisableQueryLogging));
				}
				else
				{
					stringBuilder.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_EnableQueryLogging));
				}
				stringBuilder.Append("</a>");
			}
			stringBuilder.Append("</div>");
			tableCell20.Controls.Add(new LiteralControl(stringBuilder.ToString()));
		}
		catch (Exception ex16)
		{
			SearchAdminDashboardWebPart.LogException(ex16);
			SPException ex17 = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ConvertToSPException(ex16, currentSearchApplication);
			if (ex17 == null)
			{
				tableCell20.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_ShowErrorsHeaderText);
			}
			else
			{
				tableCell20.Text = ex17.Message;
			}
		}
		ULS.SendTraceTag(1684943468u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchAppSystemWebPart: Query logging - {0}.", SearchAdminDashboardWebPart.FormatTimeSpan(DateTime.UtcNow.Subtract(utcNow2)));
		num++;
		utcNow2 = DateTime.UtcNow;
		TableRow tableRow11 = CreateTableRow(num);
		contentTable.Rows.Add(tableRow11);
		TableCell tableCell21 = CreateTableCell();
		tableRow11.Cells.Add(tableCell21);
		tableCell21.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.AdminWebPart_SearchCenterSettings));
		tableCell21.ID = ID + "_SearchCenterSettings";
		TableCell tableCell22 = CreateTableCell();
		tableRow11.Cells.Add(tableCell22);
		try
		{
			string text4 = null;
			string navigateUrl = "javascript:" + ClientID + "_pdialog('" + SPHttpUtility.EcmaScriptStringLiteralEncode(SearchApplicationAdminPageBase.FormatPageUrl("/_admin/search/searchcentersettings.aspx", currentSearchApplication)) + "');";
			if (currentSearchApplication != null)
			{
				text4 = currentSearchApplication.SearchCenterUrl;
			}
			if (!AccessedInReadOnlyMode)
			{
				if (string.IsNullOrWhiteSpace(text4))
				{
					text4 = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.AdminWebPart_SearchCenterSettingsSet);
				}
				HyperLink hyperLink = new HyperLink();
				hyperLink.ID = ID + "_SearchCenterSettingsLink";
				hyperLink.Text = SPHttpUtility.HtmlEncode(text4);
				hyperLink.NavigateUrl = navigateUrl;
				tableCell22.Controls.Add(hyperLink);
			}
			else
			{
				tableCell22.Text = ((!string.IsNullOrWhiteSpace(text4)) ? text4 : Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_None));
			}
		}
		catch (Exception ex18)
		{
			SearchAdminDashboardWebPart.LogException(ex18);
			SPException ex19 = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ConvertToSPException(ex18, currentSearchApplication);
			if (ex19 == null)
			{
				tableCell22.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_ShowErrorsHeaderText);
			}
			else
			{
				tableCell22.Text = ex19.Message;
			}
		}
		ULS.SendTraceTag(1922389u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchAppSystemWebPart: Search Center URL - {0}.", SearchAdminDashboardWebPart.FormatTimeSpan(DateTime.UtcNow.Subtract(utcNow2)));
		ULS.SendTraceTag(1684943469u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchAppSystemWebPart: Total - {0}.", SearchAdminDashboardWebPart.FormatTimeSpan(DateTime.UtcNow.Subtract(utcNow)));
	}

	private string GetStatusString(SearchServiceApplication searchApp)
	{
		string text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SystemAdminWebPart_SSAStatusRunning);
		int num = searchApp.IsPaused();
		bool newString = true;
		if ((num & 6) != 0)
		{
			text = GetFormattedString(text, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SystemAdminWebPart_StatusBackup), ref newString);
		}
		if ((num & 0x60) != 0)
		{
			text = GetFormattedString(text, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SystemAdminWebPart_StatusRefactoring), ref newString);
		}
		if ((num & 0x80) != 0)
		{
			text = GetFormattedString(text, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SystemAdminWebPart_StatusExternalRequest), ref newString);
		}
		if ((num & 0x100) != 0)
		{
			text = GetFormattedString(text, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SystemAdminWebPart_StatusIndexReset), ref newString);
		}
		if (!newString)
		{
			text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SystemAdminWebPart_StatusFormat), new object[1] { text });
		}
		return text;
	}

	private string GetBackgroundStatusString(SearchServiceApplication searchApp, Microsoft.Office.Server.Search.Administration.Content content)
	{
		string text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SystemAdminWebPart_BackgroundNoActivity);
		bool newString = true;
		int num = searchApp.IsPaused();
		Ranking ranking = new Ranking(searchApp, RankingFilter.Administration, new SearchObjectOwner(Guid.Empty, Guid.Empty, Guid.Empty, Guid.Empty));
		if (num == 0 && (ranking.Status == AnalysisState.Running || ranking.Status == AnalysisState.Starting))
		{
			text = GetFormattedString(text, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SystemAdminWebPart_BackgroundComputingRanking), ref newString);
		}
		if (num == 0 && content.DeleteCrawlInProgress())
		{
			text = GetFormattedString(text, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SystemAdminWebPart_BackgroundDeleting), ref newString);
		}
		if (searchApp.BackupIsRunning || searchApp.RestoreIsRunning)
		{
			text = GetFormattedString(text, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SystemAdminWebPart_StatusBackup), ref newString);
		}
		return text;
	}

	private string GetFormattedString(string strStatus, string resourceString, ref bool newString)
	{
		string format = "{0}";
		string text;
		string text2;
		if (newString)
		{
			text = resourceString;
			text2 = string.Empty;
			newString = false;
		}
		else
		{
			text = strStatus;
			text2 = resourceString;
			format = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SystemAdminWebPart_StatusHelpFormat);
		}
		strStatus = string.Format(CultureInfo.InvariantCulture, format, new object[2] { text, text2 });
		return strStatus;
	}

	protected override void HandleCallBackEvent()
	{
		SearchServiceApplication currentSearchApplication = SearchApplicationAdminPageBase.GetCurrentSearchApplication(HttpContext.Current.Request, cached: false);
		if (string.Equals(callBackArg, "AlertsOn", StringComparison.OrdinalIgnoreCase))
		{
			currentSearchApplication.AlertsEnabled = true;
			currentSearchApplication.Update();
		}
		else if (string.Equals(callBackArg, "AlertsOff", StringComparison.OrdinalIgnoreCase))
		{
			currentSearchApplication.AlertsEnabled = false;
			currentSearchApplication.Update();
		}
		else if (string.Equals(callBackArg, "UsageOn", StringComparison.OrdinalIgnoreCase))
		{
			currentSearchApplication.QueryLoggingEnabled = true;
			currentSearchApplication.Update();
		}
		else if (string.Equals(callBackArg, "UsageOff", StringComparison.OrdinalIgnoreCase))
		{
			currentSearchApplication.QueryLoggingEnabled = false;
			currentSearchApplication.Update();
		}
	}

	public SearchApplicationSystemStatus()
	{
	}
}
