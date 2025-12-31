using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.RecordsManagement.Reporting;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.RecordsManagement.Holds;

internal class HoldReportsWriter : IDisposable
{
	internal class HoldReportEntry
	{
		public SPListItem HoldItem;

		public IPushReportData Report;

		public bool PendingRelease;

		public int FailureCount;
	}

	private SPSite m_site;

	private Dictionary<string, HoldReportEntry> m_htHoldReport;

	private string[] m_formatedReportRow = new string[2];

	public HoldReportsWriter(SPSite site)
	{
		m_htHoldReport = new Dictionary<string, HoldReportEntry>();
		m_site = site;
	}

	public void Dispose()
	{
		Dictionary<string, HoldReportEntry>.Enumerator enumerator = m_htHoldReport.GetEnumerator();
		while (enumerator.MoveNext())
		{
			if (enumerator.Current.Value.Report != null)
			{
				enumerator.Current.Value.Report.Dispose();
			}
		}
	}

	public void Initialize(Dictionary<string, SPList> holdsLists)
	{
		Dictionary<string, SPList>.Enumerator enumerator = holdsLists.GetEnumerator();
		while (enumerator.MoveNext())
		{
			SPListItemCollection items = enumerator.Current.Value.Items;
			IEnumerator enumerator2 = items.GetEnumerator();
			while (enumerator2.MoveNext())
			{
				SPListItem sPListItem = (SPListItem)enumerator2.Current;
				HoldReportEntry holdReportEntry = new HoldReportEntry();
				holdReportEntry.HoldItem = sPListItem;
				holdReportEntry.Report = null;
				holdReportEntry.PendingRelease = (string)sPListItem[Hold.HoldsListColumn_HoldStatusInternal] == Utility.GetWebLangResourceString(sPListItem.Web, PolicyResourceManager.Ids.HoldIsPendingRelease);
				holdReportEntry.FailureCount = 0;
				m_htHoldReport.Add(Hold.GetHoldSpecificUrl(m_site, sPListItem), holdReportEntry);
			}
		}
	}

	public void WriteReportsAndProcessMissingHolds(SPFieldMultiChoiceValue holdsForItem, SPListItem item, bool removeMissingHolds)
	{
		SPFieldMultiChoiceValue sPFieldMultiChoiceValue = new SPFieldMultiChoiceValue();
		bool flag = false;
		List<SPListItem> list = new List<SPListItem>();
		List<string> list2 = new List<string>();
		for (int i = 0; i < holdsForItem.Count; i++)
		{
			string text = holdsForItem[i];
			if (string.IsNullOrEmpty(text))
			{
				throw new ArgumentNullException("holdsForItem");
			}
			if (m_htHoldReport.ContainsKey(text))
			{
				if (!m_htHoldReport[text].PendingRelease)
				{
					HoldReportEntry holdReportEntry = m_htHoldReport[text];
					IPushReportData pushReportData = holdReportEntry.Report;
					if (pushReportData == null)
					{
						if (holdReportEntry.HoldItem == null)
						{
							throw new ArgumentException("m_htHoldReport");
						}
						pushReportData = (holdReportEntry.Report = CreateNewReport(holdReportEntry.HoldItem));
						m_htHoldReport[text] = holdReportEntry;
						ULS.SendTraceTag(1647930998u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "New hold report entry created for {0}.", text);
					}
					CreateFormattedRow(SPUrlUtility.CombineUrl(item.Web.Url, item.Url), item.Title);
					pushReportData.WriteNextRow(m_formatedReportRow);
					sPFieldMultiChoiceValue.Add(text);
				}
				else if (removeMissingHolds)
				{
					flag = true;
					SPListItem holdItem = m_htHoldReport[text].HoldItem;
					list.Add(holdItem);
					ULS.SendTraceTag(1647930999u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Removing item {0} from hold {1}.", item.Url, holdItem.Url);
					list2.Add(text);
					Hold.WriteHoldAuditLog(item, holdItem, null);
				}
			}
			else if (removeMissingHolds)
			{
				flag = true;
				Hold.WriteHoldAuditLog(item, text);
			}
		}
		if (!flag || !removeMissingHolds || Hold.RemoveHoldProcessHeldItem(item, sPFieldMultiChoiceValue, list, bThrow: false))
		{
			return;
		}
		foreach (string item2 in list2)
		{
			m_htHoldReport[item2].FailureCount++;
		}
	}

	private void CreateFormattedRow(string url, string holdTitle)
	{
		m_formatedReportRow[0] = holdTitle;
		m_formatedReportRow[1] = url;
	}

	private IPushReportData CreateNewReport(SPListItem hold)
	{
		ExcelTemplateReport holdReport = Hold.GetHoldReport(m_site);
		return holdReport.GetPushReportData((int reportNumber) => Hold.ReportNameGenerator(m_site, hold, reportNumber), delegate(Stream reportStream, ReportBase reportBasedExcelTemplateReport)
		{
			SaveReport(m_site, hold, reportStream, reportBasedExcelTemplateReport);
		}, () => Hold.GetHoldReportParameters(hold));
	}

	private static void SaveReport(SPSite currentSite, SPListItem hold, Stream reportStream, ReportBase reportBasedExcelTemplateReport)
	{
		SPFile sPFile = null;
		bool flag = false;
		SPWeb web = hold.Web;
		ExcelTemplateReport excelTemplateReport = (ExcelTemplateReport)reportBasedExcelTemplateReport;
		try
		{
			SPList holdReportsList = Hold.GetHoldReportsList(web);
			sPFile = ContentIterator.GetFileInFolder(holdReportsList.RootFolder, excelTemplateReport.FileName);
		}
		catch
		{
			try
			{
				sPFile = Hold.GetHoldReportsList(web).RootFolder.Files.Add(SPHttpUtility.UrlPathEncode(excelTemplateReport.FileName, allowHashParameter: true), reportStream, overwrite: false);
				sPFile.Item[Hold.HoldsReportListColumn_SiteUrl] = SPHttpUtility.UrlPathEncode(currentSite.Url, allowHashParameter: true);
				sPFile.Item[Hold.HoldsReportListColumn_HoldItem] = hold.Title;
				sPFile.Item[Hold.HoldsReportListColumn_HoldItemUrl] = SPUrlUtility.CombineUrl(web.ServerRelativeUrl, hold.Url);
				sPFile.Item.Update();
				flag = true;
			}
			catch (Exception ex)
			{
				ULSEvent.eventDlcHoldCantGenerateReport_sss.Send(hold.Title, hold.Web.Url, ex.Message);
			}
		}
		if (flag || sPFile == null)
		{
			return;
		}
		try
		{
			if (sPFile.CheckOutType != SPFile.SPCheckOutType.None)
			{
				sPFile.CheckIn("");
			}
			sPFile.CheckOut();
			sPFile.SaveBinary(reportStream);
			sPFile.CheckIn("");
		}
		catch (Exception ex2)
		{
			ULSEvent.eventDlcHoldCantSaveReport_sss.Send(hold.Title, hold.Web.Url, ex2.Message);
		}
	}

	public void EndAllReports()
	{
		Dictionary<string, HoldReportEntry>.Enumerator enumerator = m_htHoldReport.GetEnumerator();
		while (enumerator.MoveNext())
		{
			if (enumerator.Current.Value.Report != null)
			{
				enumerator.Current.Value.Report.EndPushReport();
			}
			if (enumerator.Current.Value.PendingRelease && enumerator.Current.Value.FailureCount == 0)
			{
				SPListItem holdItem = enumerator.Current.Value.HoldItem;
				int iD = holdItem.ID;
				SPWeb web = holdItem.Web;
				holdItem[Hold.HoldsListColumn_HoldStatusInternal] = Utility.GetWebLangResourceString(web, PolicyResourceManager.Ids.HoldReadyForDelete);
				holdItem.SystemUpdate();
				holdItem = Hold.GetHold(web, iD);
				holdItem.Delete();
			}
		}
	}
}
