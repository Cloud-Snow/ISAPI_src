using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.RecordsManagement.Reporting;
using Microsoft.SharePoint;

namespace Microsoft.Office.RecordsManagement.Holds;

internal class HoldReport : IReportDataSource, IDisposable
{
	internal const string s_strReqdParamWeb = "Web";

	internal const string s_strReqdParamHold = "Hold";

	internal const string s_strReqdParamHeldItems = "HeldItems";

	internal const int cColumns = 2;

	internal const int iColumnTitle = 0;

	internal const int iColumnUrl = 1;

	private SPWeb m_web;

	private SPListItem m_hold;

	private List<KeyValuePair<string, string>> m_heldItems;

	private int m_iRowData;

	private string[] m_rgstrColData = new string[2];

	public bool HasMoreData
	{
		get
		{
			if (m_heldItems != null)
			{
				return m_iRowData < m_heldItems.Count;
			}
			return false;
		}
	}

	public void Dispose()
	{
	}

	public void StartQuery(SPSite site, Hashtable query)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (query == null)
		{
			throw new ArgumentNullException("query");
		}
		m_web = query["Web"] as SPWeb;
		m_hold = query["Hold"] as SPListItem;
		m_heldItems = query["HeldItems"] as List<KeyValuePair<string, string>>;
		if (m_web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (!Hold.IsHoldEnabled(m_web))
		{
			throw new SPException(Utility.GetResourceString(PolicyResourceManager.Ids.Reporting_Err_NoData));
		}
		if (m_hold == null)
		{
			throw new ArgumentNullException("hold");
		}
		if (m_heldItems == null)
		{
			throw new ArgumentNullException("heldItems");
		}
	}

	public void StartReport(Hashtable parameters)
	{
		if (parameters == null)
		{
			throw new ArgumentNullException("parameters");
		}
		SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue((string)m_hold[Hold.HoldsListColumn_ManagedBy]);
		parameters["HoldName"] = m_hold.Title;
		parameters["HoldDesc"] = (string)m_hold[Hold.HoldsListColumn_Description];
		parameters["HoldManager"] = sPFieldLookupValue.LookupValue;
		parameters["HoldDiscoveryQueries"] = (string)m_hold[Hold.HoldsListColumn_HoldSearchQueries];
		parameters["RptDate"] = ReportBase.StrPrettyPrint(DateTime.UtcNow);
	}

	public string[] GetNextDataRow()
	{
		if (m_heldItems != null && m_iRowData < m_heldItems.Count)
		{
			m_rgstrColData[0] = m_heldItems[m_iRowData].Key;
			m_rgstrColData[1] = m_heldItems[m_iRowData].Value;
			m_iRowData++;
		}
		else if (m_heldItems != null && m_heldItems.Count == 0)
		{
			m_heldItems = null;
		}
		else
		{
			m_rgstrColData = null;
		}
		return m_rgstrColData;
	}
}
