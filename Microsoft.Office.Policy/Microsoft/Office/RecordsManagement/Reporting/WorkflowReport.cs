using System;
using System.Collections;
using System.Globalization;
using System.Text;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.Office.RecordsManagement.Reporting;

/// <summary>Enables you to generate a workflow report.</summary>
public class WorkflowReport : IReportingQuery, IReportDataSource, IDisposable
{
	/// <summary>The GUID of the approval workflow instance that should be reported.</summary>
	public const string strParamAssociationId = "AssociationId";

	/// <summary>The IDs of the workflow events that should be contained in the report.</summary>
	public const string strParamEventIds = "EventIds";

	internal const int cNumColumns = 13;

	internal const int iColumnWorkflowInstance = 0;

	internal const int iColumnWorkflowAssociation = 1;

	internal const int iColumnWorkflowTemplate = 2;

	internal const int iColumnList = 3;

	internal const int iColumnItem = 4;

	internal const int iColumnUser = 5;

	internal const int iColumnOccurred = 6;

	internal const int iColumnEvent = 7;

	internal const int iColumnGroup = 8;

	internal const int iColumnOutcome = 9;

	internal const int iColumnDuration = 10;

	internal const int iColumnDescription = 11;

	internal const int iColumnOtherData = 12;

	/// <summary>The workflow instance which should be reported.</summary>
	public const string strColumnWorkflowInstance = "WorkflowInstance";

	/// <summary>The approval workflow instance.</summary>
	public const string strColumnWorkflowAssociation = "WorkflowAssociation";

	/// <summary>The template used for the workflows, if only reporting workflows that are based on certain template.</summary>
	public const string strColumnWorkflowTemplate = "WorkflowTemplate";

	/// <summary>The list with which the workflow is associated with which needs to be reported.</summary>
	public const string strColumnList = "List";

	/// <summary>The item with which the workflow instance is associated with which needs to be reported.</summary>
	public const string strColumnItem = "Item";

	/// <summary>The user name, if only reporting workflows executed by a certain user.</summary>
	public const string strColumnUser = "User";

	/// <summary>true if only reporting workflows that have already executed.</summary>
	public const string strColumnOccurred = "Occurred";

	/// <summary>The event that needs to be reported.</summary>
	public const string strColumnEvent = "Event";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public const string strColumnGroup = "Group";

	/// <summary>The outcome of the workflow event, if only reporting a certain type of outcome.</summary>
	public const string strColumnOutcome = "Outcome";

	/// <summary>The duration of the workflow events that needs to be reported.</summary>
	public const string strColumnDuration = "Duration";

	/// <summary>A description of the report that needs to be reported.</summary>
	public const string strColumnDescription = "Description";

	/// <summary>Custom data.</summary>
	public const string strColumnOtherData = "Data";

	private SPWeb m_web;

	private SPListItemCollection m_items;

	private string[] m_rgstrColData = new string[13];

	private int m_iRowData;

	private Hashtable htAssociations;

	private Hashtable htLists;

	private SPList listAssociation;

	private Hashtable htListItems;

	public bool HasMoreData
	{
		get
		{
			if (m_items != null)
			{
				return m_iRowData < m_items.Count;
			}
			return false;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public WorkflowReport()
	{
	}

	public void Dispose()
	{
		CloseWeb();
	}

	private void CloseWeb()
	{
		if (m_web != null)
		{
			m_web.Close();
			m_web = null;
		}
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
		string text = query["List"] as string;
		if (string.IsNullOrEmpty(text))
		{
			throw new ArgumentException("strListId");
		}
		string text2 = query["web"] as string;
		if (string.IsNullOrEmpty(text2))
		{
			throw new ArgumentException("strWebId");
		}
		SPWeb sPWeb = (m_web = site.OpenWeb(new Guid(text2)));
		SPList sPList = sPWeb.Lists[new Guid(text)];
		if (sPList != null && sPWeb != null)
		{
			string g = query["AssociationId"] as string;
			SPWorkflowAssociation association = GetAssociation(sPList, new Guid(g));
			SPList sPList2 = sPWeb.Lists[association.HistoryListId];
			object obj = query["EventIds"];
			if (obj is int)
			{
				obj = new int[1] { (int)obj };
			}
			int[] eventIds = obj as int[];
			InitPrettyPrintInfo(sPList);
			SPQuery sPQuery = new SPQuery();
			sPQuery.Query = StrFormQuery(association, eventIds);
			m_items = sPList2.GetItems(sPQuery);
		}
	}

	public void StartReport(Hashtable parameters)
	{
		if (parameters == null)
		{
			throw new ArgumentNullException("parameters");
		}
	}

	public string[] GetNextDataRow()
	{
		SPListItem sPListItem = ((m_items != null && m_iRowData < m_items.Count) ? m_items[m_iRowData++] : null);
		if (sPListItem == null)
		{
			m_rgstrColData = null;
		}
		else
		{
			m_rgstrColData[0] = ReportBase.StrPrettyPrintGuid(sPListItem["WorkflowInstance"]);
			m_rgstrColData[1] = StrPrettyPrintAssociation(sPListItem["WorkflowAssociation"]);
			m_rgstrColData[2] = ReportBase.StrPrettyPrintGuid(sPListItem["WorkflowTemplate"]);
			m_rgstrColData[3] = StrPrettyPrintList(sPListItem["List"]);
			m_rgstrColData[4] = StrPrettyPrintListItem(sPListItem["Item"]);
			m_rgstrColData[5] = StrPrettyPrintUserName(sPListItem["User"]);
			m_rgstrColData[6] = ReportBase.StrPrettyPrint(sPListItem["Occurred"]);
			m_rgstrColData[7] = StrPrettyPrintEvent(sPListItem["Event"]);
			m_rgstrColData[8] = ReportBase.StrPrettyPrint(sPListItem["Group"]);
			m_rgstrColData[9] = ReportBase.StrPrettyPrint(sPListItem["Outcome"]);
			m_rgstrColData[10] = StrPrettyPrintDuration(sPListItem["Duration"]);
			m_rgstrColData[11] = ReportBase.StrPrettyPrint(sPListItem["Description"]);
			m_rgstrColData[12] = ReportBase.StrPrettyPrint(sPListItem["Data"]);
		}
		return m_rgstrColData;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="site"></param>
	/// <param name="query"></param>
	public object[][,] RetrieveData(SPSite site, Hashtable query)
	{
		try
		{
			StartQuery(site, query);
			object[,] array = RgrgoFromItems();
			return new object[1][,] { array };
		}
		finally
		{
			CloseWeb();
		}
	}

	protected object[,] RgrgoFromItems()
	{
		object[,] array = new object[((m_items != null) ? m_items.Count : 0) + 1, 13];
		WriteHeaders(array);
		int num = 1;
		for (string[] nextDataRow = GetNextDataRow(); nextDataRow != null; nextDataRow = GetNextDataRow())
		{
			for (int i = 0; i < nextDataRow.Length; i++)
			{
				array[num, i] = nextDataRow[i];
			}
			num++;
		}
		return array;
	}

	private static void WriteHeaders(object[,] rgrgo)
	{
		rgrgo[0, 0] = Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportTemplate_WorkflowInstance);
		rgrgo[0, 1] = Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportTemplate_WorkflowAssociation);
		rgrgo[0, 2] = Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportTemplate_WorkflowTemplate);
		rgrgo[0, 3] = Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportTemplate_List);
		rgrgo[0, 4] = Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportTemplate_Item);
		rgrgo[0, 5] = Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportTemplate_User);
		rgrgo[0, 6] = Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportTemplate_Occurred);
		rgrgo[0, 7] = Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportTemplate_Event);
		rgrgo[0, 8] = Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportTemplate_Group);
		rgrgo[0, 9] = Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportTemplate_Outcome);
		rgrgo[0, 10] = Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportTemplate_Duration);
		rgrgo[0, 11] = Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportTemplate_Description);
		rgrgo[0, 12] = Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportTemplate_Other);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="list"></param>
	protected void InitPrettyPrintInfo(SPList list)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		SPWorkflowAssociationCollection workflowAssociations = list.WorkflowAssociations;
		SPWorkflowAssociation sPWorkflowAssociation = null;
		int num = 0;
		num = 0;
		htAssociations = new Hashtable();
		for (; num < workflowAssociations.Count; num++)
		{
			sPWorkflowAssociation = workflowAssociations[num];
			htAssociations[sPWorkflowAssociation.Id] = sPWorkflowAssociation.Name;
		}
		htLists = new Hashtable();
		htLists[list.ID] = list.Title;
		listAssociation = list;
		htListItems = new Hashtable();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="oAssociationId"></param>
	protected string StrPrettyPrintAssociation(object oAssociationId)
	{
		string text = null;
		if (oAssociationId != null)
		{
			Guid guid = new Guid(oAssociationId.ToString());
			text = htAssociations[guid] as string;
			if (string.IsNullOrEmpty(text))
			{
				text = ReportBase.StrPrettyPrintGuid(guid);
			}
		}
		return text;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="oListId"></param>
	protected string StrPrettyPrintList(object oListId)
	{
		string text = null;
		if (oListId != null)
		{
			Guid guid = new Guid(oListId.ToString());
			text = htLists[guid] as string;
			if (string.IsNullOrEmpty(text))
			{
				text = ReportBase.StrPrettyPrintGuid(guid);
			}
		}
		return text;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="oListItemId"></param>
	protected string StrPrettyPrintListItem(object oListItemId)
	{
		string text = null;
		if (oListItemId != null)
		{
			int num = ((oListItemId is int) ? ((int)oListItemId) : int.Parse(oListItemId.ToString(), CultureInfo.InvariantCulture));
			text = htListItems[num] as string;
			if (string.IsNullOrEmpty(text))
			{
				try
				{
					SPListItem itemById = listAssociation.GetItemById(num);
					text = itemById.Name;
					htListItems[num] = text;
				}
				catch
				{
					text = ReportBase.StrPrettyPrint(num);
					htListItems[num] = text;
				}
			}
		}
		return text;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="oUserId"></param>
	protected string StrPrettyPrintUserName(object oUserId)
	{
		SPFieldUserValue sPFieldUserValue = new SPFieldUserValue(listAssociation.ParentWeb, ReportBase.StrPrettyPrint(oUserId));
		return sPFieldUserValue.LookupValue;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="oEvent"></param>
	protected static string StrPrettyPrintEvent(object oEvent)
	{
		string result = null;
		if (oEvent != null)
		{
			int num = -1;
			try
			{
				num = int.Parse(ReportBase.StrPrettyPrint(oEvent), CultureInfo.InvariantCulture);
			}
			catch
			{
			}
			result = num switch
			{
				1 => Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportEvent_WorkflowStarted), 
				2 => Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportEvent_WorkflowCompleted), 
				3 => Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportEvent_WorkflowCancelled), 
				4 => Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportEvent_WorkflowDeleted), 
				5 => Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportEvent_TaskCreated), 
				6 => Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportEvent_TaskCompleted), 
				7 => Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportEvent_TaskModified), 
				8 => Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportEvent_TaskRolledBack), 
				9 => Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportEvent_TaskDeleted), 
				10 => Utility.GetResourceString(PolicyResourceManager.Ids.WorkflowReportEvent_WorkflowError), 
				_ => num.ToString(CultureInfo.InvariantCulture), 
			};
		}
		return result;
	}

	protected static string StrPrettyPrintDuration(object oDuration)
	{
		double num = 0.0;
		if (oDuration != null)
		{
			double num2 = (double)oDuration;
			num = num2 / 36000000000.0;
		}
		return ReportBase.StrPrettyPrint(num);
	}

	/// <summary>Returns the approval workflow instance with the specified GUID that is associated with the specified list.</summary>
	/// <param name="list">The list with which the specified approval is associated.</param>
	/// <param name="guidID">A particular workflow instance.</param>
	protected static SPWorkflowAssociation GetAssociation(SPList list, Guid associationId)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		SPWorkflowAssociation sPWorkflowAssociation = list.WorkflowAssociations[associationId];
		SPContentTypeCollection contentTypes = list.ContentTypes;
		for (int i = 0; i < contentTypes.Count; i++)
		{
			if (sPWorkflowAssociation != null)
			{
				break;
			}
			SPContentType sPContentType = contentTypes[i];
			sPWorkflowAssociation = sPContentType.WorkflowAssociations[associationId];
		}
		return sPWorkflowAssociation;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="wa"></param>
	/// <param name="eventIds"></param>
	protected static string StrFormQuery(SPWorkflowAssociation wa, int[] eventIds)
	{
		string result = null;
		if (wa != null)
		{
			bool flag = eventIds != null && eventIds.Length > 0;
			StringBuilder stringBuilder = new StringBuilder("<OrderBy><FieldRef Name=\"Occurred\" Ascending=\"TRUE\"/></OrderBy><Where>");
			if (flag)
			{
				stringBuilder.Append("<And>");
			}
			AppendEqClause(stringBuilder, "WorkflowAssociation", "Text", wa.Id.ToString("B", CultureInfo.InvariantCulture));
			if (flag)
			{
				for (int i = 1; i < eventIds.Length; i++)
				{
					stringBuilder.Append("<Or>");
				}
				AppendEqClause(stringBuilder, "Event", "Text", eventIds[0].ToString(CultureInfo.InvariantCulture));
				for (int j = 1; j < eventIds.Length; j++)
				{
					AppendEqClause(stringBuilder, "Event", "Text", eventIds[j].ToString(CultureInfo.InvariantCulture));
					stringBuilder.Append("</Or>");
				}
				stringBuilder.Append("</And>");
			}
			stringBuilder.Append("</Where>");
			result = stringBuilder.ToString();
		}
		return result;
	}

	private static void AppendEqClause(StringBuilder sb, string fieldName, string fieldType, string fieldValue)
	{
		sb.AppendFormat("<Eq><FieldRef Name=\"{0}\" /><Value Type=\"{1}\">{2}</Value></Eq>", fieldName, fieldType, fieldValue);
	}
}
