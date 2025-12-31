using System;
using System.Globalization;
using System.IO;
using System.Xml.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing;

namespace Microsoft.Office.DocumentManagement.Internal;

internal class Crawler : TimerJobUtility
{
	protected string m_siteUrl;

	protected string m_webUrl;

	protected string m_listName;

	protected string m_itemName;

	protected long m_cSkipped;

	protected long m_cAssigned;

	protected long m_cFailed;

	protected long m_cCheckedOut;

	protected bool m_fOverwriteExisting;

	public Crawler(SPJobState jobState)
		: base("'Document ID Assignment' Timer Job", jobState)
	{
	}

	public void ProcessSingleWorkItem(SPWorkItem workItem, WorkItemTimerJobState timerJobState)
	{
		ULS.SendTraceTag(1668182329u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID: Crawler/ProcessSingleWorkItem");
		try
		{
			DocIdWorkitem docIdWorkitem;
			using (StringReader textReader = new StringReader(workItem.TextPayload))
			{
				XmlSerializer xmlSerializer = new XmlSerializer(typeof(DocIdWorkitem));
				docIdWorkitem = xmlSerializer.Deserialize(textReader) as DocIdWorkitem;
			}
			m_siteUrl = timerJobState.Site.Url;
			m_fOverwriteExisting = docIdWorkitem.fOverwriteExisting;
			ULS.SendTraceTag(1668182576u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID: Crawler/ProcessSingleWorkItem: site={0}, OverwriteExisting={1}", m_siteUrl, m_fOverwriteExisting);
			ProcessSite(timerJobState.Site, delegate(SPSite site)
			{
				ProcessSite(site, ProcessSingleWeb, delegate(SPWeb web, Exception ex2)
				{
					ULS.SendTraceTag(913011575u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID assignment job exception processing site {0}, web {1}: {2}", m_siteUrl, m_webUrl, ex2);
					return false;
				});
			});
			long result = 0L;
			string text = timerJobState.Site.RootWeb.Properties["docid_diwi_lf"];
			if (!string.IsNullOrEmpty(text))
			{
				long.TryParse(text, out result);
			}
			if (docIdWorkitem.Cookie > result)
			{
				timerJobState.Site.RootWeb.Properties["docid_diwi_lf"] = docIdWorkitem.Cookie.ToString(CultureInfo.InvariantCulture);
				timerJobState.Site.RootWeb.Properties.Update();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(913011576u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID assignment job exception at site {0}: {1}", m_siteUrl, ex);
		}
		ULS.SendTraceTag(913011578u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID assignment job finished for site collection at {0}: {1} assigned, {2} skipped, {3} checked out, {4} failed.", m_siteUrl, m_cAssigned, m_cSkipped, m_cCheckedOut, m_cFailed);
		if (m_cFailed != 0)
		{
			ULS.SendTraceTag(913011760u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID assignment job finished for site collection at {0} with {1} errors.", m_siteUrl, m_cFailed);
		}
	}

	protected void ProcessSingleWeb(SPWeb web)
	{
		m_webUrl = web.Url;
		ProcessLists(web.Lists, delegate(SPList list)
		{
			m_listName = list.Title;
			if (list.BaseType == SPBaseType.DocumentLibrary)
			{
				string strQuery = ((!list.HasExternalDataSource) ? ContentIterator.ItemEnumerationOrderByID : null);
				ProcessListItems(list, strQuery, fRecursive: true, delegate(SPListItemCollection items)
				{
					ProcessItems(items, fIncludeFolderItems: true, fIterateInReverseOrder: false, ProcessSingleItem, delegate(SPListItem item, Exception ex)
					{
						m_cFailed++;
						if (m_cFailed == 1)
						{
							ULS.SendTraceTag(913011573u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID assignment job exception processing site {0}, web {1}, list {2}, item {3}: {4}", m_siteUrl, m_webUrl, m_listName, m_itemName, ex);
						}
						return false;
					});
				}, (SPListItemCollection items, Exception e) => true);
			}
		}, delegate(SPList list, Exception ex)
		{
			ULS.SendTraceTag(913011574u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID assignment job exception processing site {0}, web {1}, list {2}: {3}", m_siteUrl, m_webUrl, m_listName, ex);
			return false;
		});
	}

	protected void ProcessSingleItem(SPListItem item)
	{
		m_itemName = item.Name;
		SPContentTypeId contentTypeId = item.ContentTypeId;
		bool flag = false;
		if (!contentTypeId.IsChildOf(SPBuiltInContentTypeId.Document) && !(flag = contentTypeId.IsChildOf(DlcContentTypeIds.DocumentSet)))
		{
			return;
		}
		bool flag2 = CommonUtilities.IsRecord(item);
		if (!flag)
		{
			SPFile file = item.File;
			if (!flag2 && file != null && (file.CheckOutType == SPFile.SPCheckOutType.Online || file.CheckOutType == SPFile.SPCheckOutType.Offline))
			{
				m_cCheckedOut++;
				return;
			}
		}
		bool flag3 = m_fOverwriteExisting;
		if (!flag3)
		{
			string value = (string)item["_dlc_DocId"];
			flag3 = string.IsNullOrEmpty(value);
		}
		if (flag3)
		{
			if (flag2)
			{
				CommonUtilities.BypassLocks(item, delegate(SPListItem argItem)
				{
					DocumentId.AssignDocId(argItem);
				});
			}
			else
			{
				DocumentId.AssignDocId(item);
			}
			m_cAssigned++;
		}
		else
		{
			m_cSkipped++;
		}
	}
}
