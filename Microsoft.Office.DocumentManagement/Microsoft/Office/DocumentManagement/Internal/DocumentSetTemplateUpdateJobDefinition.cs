using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.DocumentManagement.DocumentSets;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.DocumentManagement.Internal;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public sealed class DocumentSetTemplateUpdateJobDefinition : SPWorkItemJobDefinition
{
	internal const string ContentTypeOperationString = "CT";

	internal const string SharedFieldOperationString = "SF";

	internal const string AllOperationString = "ALL";

	internal const int TimeToWaitInMinutes = 10;

	private WorkItemTimerJobState m_timerJobState;

	internal static Guid DocumentSetTemplateUpdateWorkItemGuid = new Guid("9D80DFEF-4729-420F-9855-022C28530E1E");

	internal static string DefaultTimerJobName => "DocumentSetTemplateUpdate";

	public override string DisplayName => DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetTemplate_WorkitemJobName, CultureInfo.CurrentUICulture);

	public override string Description => DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetTemplate_WorkitemJobDescription, CultureInfo.CurrentUICulture);

	public override bool EnableBackup => true;

	public DocumentSetTemplateUpdateJobDefinition()
	{
	}

	public DocumentSetTemplateUpdateJobDefinition(SPWebApplication webApp)
		: base(DefaultTimerJobName, webApp)
	{
	}

	public override Guid WorkItemType()
	{
		return DocumentSetTemplateUpdateWorkItemGuid;
	}

	public override void Execute(SPJobState jobState)
	{
		m_timerJobState = new WorkItemTimerJobState(fetchWeb: true);
		try
		{
			base.Execute(jobState);
		}
		finally
		{
			m_timerJobState.Dispose();
			m_timerJobState = null;
		}
	}

	protected override bool ProcessWorkItem(SPContentDatabase contentDatabase, SPWorkItemCollection workItems, SPWorkItem workItem, SPJobState jobState)
	{
		TimerJobUtility timerJobUtility = new TimerJobUtility("Document Set Template Update Job", jobState);
		m_timerJobState.OnNextWorkItem(workItem);
		if (DocumentSet.ShouldSkipWorkItemTimerJob(m_timerJobState.Web, 10))
		{
			ULS.SendTraceTag(99657u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "DocumentSet ProcessWorkItem (template update): Skipping work item because site is not fully provisioned yet");
			return false;
		}
		return timerJobUtility.ProcessWorkItem(workItems, workItem, m_timerJobState, ProcessWorkItemCore);
	}

	private void ProcessWorkItemCore(SPWorkItem workItem, WorkItemTimerJobState timerJobState)
	{
		SPWeb web = timerJobState.Web;
		if (web == null)
		{
			ULS.SendTraceTag(2368913u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "DocumentSet ProcessWorkItem (template update): the web with id {0} is null", (workItem != null) ? workItem.WebId.ToString() : string.Empty);
			return;
		}
		SPSite site = timerJobState.Site;
		if (site.CompatibilityLevel < 15)
		{
			return;
		}
		string[] array = workItem.TextPayload.Split(':');
		string operation = array[0];
		bool pushDown = bool.Parse(array[1]);
		string ctid = array[2];
		Guid guid = new Guid(array[3]);
		if (guid != Guid.Empty)
		{
			SPList sPList = web.Lists[guid];
			if (sPList != null)
			{
				ContentIterator.EnsureFieldIndexedEx(sPList, sPList.Fields[SPBuiltInFieldId.ContentTypeId], deferIndexCreation: false);
				ProcessList(sPList, pushDown, ctid, operation);
			}
			return;
		}
		SPSite site2 = timerJobState.Site;
		for (int i = 0; i < site2.AllWebs.Count; i++)
		{
			using SPWeb sPWeb = site2.AllWebs[i];
			ContentIterator contentIterator = new ContentIterator("DocsetTemplateListIterator");
			contentIterator.ProcessLists(sPWeb.GetListsOfType(SPBaseType.DocumentLibrary), delegate(SPList list)
			{
				try
				{
					SPField sPField = list.Fields[SPBuiltInFieldId.ContentTypeId];
					if (!ShouldSkipList(list, sPField, ctid))
					{
						ContentIterator.EnsureFieldIndexedEx(list, sPField, deferIndexCreation: false);
						if (ContentIterator.ListHasItemsOfContentTypeOrChild(list, ctid, null, fRecursive: true))
						{
							ProcessList(list, pushDown, ctid, operation);
						}
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1630694251u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet ProcessWorkItem (template update): " + ex.Message);
				}
			}, null);
		}
	}

	private static void ProcessList(SPList list, bool pushDown, string ctid, string operation)
	{
		ContentIterator contentIterator = new ContentIterator("DocsetTemplateItemIterator");
		string strQuery = (pushDown ? ContentIterator.ItemsOfContentTypeOrChildQuery(ctid) : ContentIterator.ItemsOfContentTypeIdQuery(ctid));
		SPContentTypeId contentTypeId = new SPContentTypeId(ctid);
		SPContentType sPContentType = list.ContentTypes[list.ContentTypes.BestMatch(contentTypeId)];
		if (sPContentType != null)
		{
			DocumentSetTemplate documentSetTemplate = DocumentSetTemplate.GetDocumentSetTemplate(sPContentType);
			DocumentSet.ProvisionListForDocSet(list, documentSetTemplate);
		}
		uint processedItems = 0u;
		DateTime now = DateTime.Now;
		if (operation.Equals("CT"))
		{
			contentIterator.ProcessListItems(list, strQuery, fRecursive: true, delegate(SPListItemCollection items)
			{
				foreach (SPListItem item in items)
				{
					try
					{
						processedItems++;
						DocumentSet.GetDocumentSet(item.Folder).RefreshInstance();
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1832284263u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet ProcessWorkItem (template update instance refresh): " + ex.Message);
					}
				}
			}, null);
		}
		else if (operation.Equals("SF"))
		{
			contentIterator.ProcessListItems(list, strQuery, fRecursive: true, delegate(SPListItemCollection items)
			{
				foreach (SPListItem item2 in items)
				{
					try
					{
						processedItems++;
						DocumentSet documentSet = DocumentSet.GetDocumentSet(item2.Folder);
						DocumentSet.SyncMetadataCore(documentSet);
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1832284264u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet ProcessWorkItem (template update metadata sync): " + ex.Message);
					}
				}
			}, null);
		}
		else if (operation.Equals("ALL"))
		{
			contentIterator.ProcessListItems(list, strQuery, fRecursive: true, delegate(SPListItemCollection items)
			{
				foreach (SPListItem item3 in items)
				{
					try
					{
						processedItems++;
						DocumentSet documentSet = DocumentSet.GetDocumentSet(item3.Folder);
						documentSet.RefreshInstance();
						DocumentSet.SyncMetadataCore(documentSet);
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1832284265u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet ProcessWorkItem (template update all): " + ex.Message);
					}
				}
			}, null);
		}
		DateTime now2 = DateTime.Now;
		TimeSpan timeSpan = now2 - now;
		double num = ((timeSpan.TotalSeconds > 0.0) ? ((double)processedItems / timeSpan.TotalSeconds) : 0.0);
		ULS.SendTraceTag(299158u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "DocumentSet ProcessWorkItem (updated {0} items in {1} seconds for a rate of {2} items/second)", new object[3] { processedItems, timeSpan.TotalSeconds, num }));
	}

	private static bool ShouldSkipList(SPList list, SPField contentTypeIdField, string ctid)
	{
		bool result = false;
		if (list.BaseTemplate == (SPListTemplateType)850)
		{
			result = true;
		}
		else if (!contentTypeIdField.Indexed)
		{
			result = true;
			SPContentTypeId sPContentTypeId = new SPContentTypeId(ctid);
			foreach (SPContentType contentType in list.ContentTypes)
			{
				if (contentType.Id.IsChildOf(sPContentTypeId) || contentType.Id == sPContentTypeId)
				{
					result = false;
					break;
				}
			}
		}
		return result;
	}
}
