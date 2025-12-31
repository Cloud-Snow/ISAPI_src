using System;
using System.Collections;
using System.Globalization;
using System.Text;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint;

namespace Microsoft.Office.RecordsManagement.Reporting;

/// <summary>Enables you to generate an audit report.</summary>
public class AuditReport : IReportingQuery, IReportDataSource, IDisposable
{
	/// <summary>Specifies the identifiers (IDs) of the audit events that the report should contain.</summary>
	public const string strParamEventIds = "EventIds";

	/// <summary>Specifies an event mask that encodes in a bitwise fashion the events and actions to report.</summary>
	public const string strParamEventMask = "EventMask";

	/// <summary>Specifies the locations that cause the events to report. </summary>
	public const string strParamEventSources = "EventSources";

	/// <summary>The logon name of the user whose actions should be reported.</summary>
	public const string strParamUserLogin = "UserLogin";

	/// <summary>Specifies the start date if the report needs to contain only actions and events that occurred beginning on a given date.</summary>
	public const string strParamRangeStart = "RangeStart";

	/// <summary>Specifies the end date if the report needs to contain only actions and events that occurred before a certain date.</summary>
	public const string strParamRangeEnd = "RangeEnd";

	/// <summary>Specifies the number of days if the report needs to contain only actions and events that occurred a given number of days before the current date.</summary>
	public const string strParamRangePreviousDays = "RangePreviousDays";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal const int cColumns = 12;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal const int iColumnSiteId = 0;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal const int iColumnItemId = 1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal const int iColumnItemType = 2;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal const int iColumnUserId = 3;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal const int iColumnDocLocation = 4;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal const int iColumnOccurred = 5;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal const int iColumnEvent = 6;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal const int iColumnEventName = 7;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal const int iColumnEventSource = 8;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal const int iColumnSourceName = 9;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal const int iColumnEventData = 10;

	protected internal const int iColumnAppId = 11;

	internal static readonly Guid[] ReportIds = new Guid[9]
	{
		new Guid("{DF9E0F20-F356-4115-9286-AC6EECBC03CE}"),
		new Guid("{9D17D03B-774C-43f9-A3C7-F0A36D981651}"),
		new Guid("{0419F825-F5C1-400d-A4FD-C53662121DD3}"),
		new Guid("{DEFF147E-8EE0-4dd5-80B3-22AFC8393B7C}"),
		new Guid("{DC686943-A739-4306-B56E-4493E270223D}"),
		new Guid("{265C1558-91FE-42ec-B941-493BA41B2D43}"),
		new Guid("{FDF74725-6A2C-4b2a-A316-7DB60B1598EE}"),
		new Guid("{40666CDA-8780-4a70-8C15-47546D66A7B6}"),
		new Guid("{F43C916F-4450-4737-B889-8078C9826841}")
	};

	internal static readonly PolicyResourceManager.Ids[] ReportNameIds = new PolicyResourceManager.Ids[9]
	{
		PolicyResourceManager.Ids.Reporting_OOBReportAuditViewsName,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditModificationsName,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditDeletesName,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditContentTypesName,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditPolicyName,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditExpirationName,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditAuditingName,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditSecurityName,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditCustomName
	};

	internal static readonly string ReportCategory = "Auditing";

	internal static readonly PolicyResourceManager.Ids[] ReportSubcategoryIds = new PolicyResourceManager.Ids[9]
	{
		PolicyResourceManager.Ids.Reporting_OOBReportAuditContentActivitySubcategory,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditContentActivitySubcategory,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditContentActivitySubcategory,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditContentActivitySubcategory,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditInfoManagementSubcategory,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditInfoManagementSubcategory,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditSecuritySubcategory,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditSecuritySubcategory,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditCustomSubcategory
	};

	internal static readonly PolicyResourceManager.Ids[] ReportDescriptionIds = new PolicyResourceManager.Ids[9]
	{
		PolicyResourceManager.Ids.Reporting_OOBReportAuditViewsDescription,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditModificationsDescription,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditDeletesDescription,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditContentTypesDescription,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditPolicyDescription,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditExpirationDescription,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditAuditingDescription,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditSecurityDescription,
		PolicyResourceManager.Ids.Reporting_OOBReportAuditCustomDescription
	};

	private string[] m_rgstrCustomEventSources;

	private SPSite m_site;

	private int m_siteCompatibilityLevel;

	private bool m_webOwnedByThis;

	private SPWeb m_web;

	private ReportPrettyPrintInfo m_prettyPrintInfo;

	private SPAuditQuery m_auditQuery;

	private SPAuditEntryCollection m_aecol;

	private SPAuditEntry m_aePeeked;

	private int m_offsetEventData;

	private int m_iRowData;

	private string[] m_rgstrColData = new string[12];

	public bool HasMoreData
	{
		get
		{
			if (m_aePeeked == null)
			{
				m_aePeeked = GetNextAuditEntry();
			}
			return m_aePeeked != null;
		}
	}

	internal static Hashtable[] GetAuditReportDefaultQueries()
	{
		SPAuditEventType[] rgae = new SPAuditEventType[1] { SPAuditEventType.Custom };
		int num = 0;
		Hashtable[] array = new Hashtable[ReportIds.Length];
		array[num++] = ReportingFeatureReceiver.CreateAuditQuery(new SPAuditEventType[1] { SPAuditEventType.View });
		array[num++] = ReportingFeatureReceiver.CreateAuditQuery(new SPAuditEventType[8]
		{
			SPAuditEventType.Update,
			SPAuditEventType.FileFragmentWrite,
			SPAuditEventType.Delete,
			SPAuditEventType.CheckOut,
			SPAuditEventType.CheckIn,
			SPAuditEventType.Undelete,
			SPAuditEventType.Copy,
			SPAuditEventType.Move
		});
		array[num++] = ReportingFeatureReceiver.CreateAuditQuery(new SPAuditEventType[2]
		{
			SPAuditEventType.Delete,
			SPAuditEventType.Undelete
		});
		array[num++] = ReportingFeatureReceiver.CreateAuditQuery(new SPAuditEventType[2]
		{
			SPAuditEventType.ProfileChange,
			SPAuditEventType.SchemaChange
		});
		array[num++] = ReportingFeatureReceiver.CreateAuditQuery(rgae, new string[1] { Utility.GetResourceString(PolicyResourceManager.Ids.AuditSource_Policy) });
		array[num++] = ReportingFeatureReceiver.CreateAuditQuery(rgae, new string[1] { Utility.GetResourceString(PolicyResourceManager.Ids.AuditSource_ExpirationPolicy) });
		array[num++] = ReportingFeatureReceiver.CreateAuditQuery(new SPAuditEventType[2]
		{
			SPAuditEventType.AuditMaskChange,
			SPAuditEventType.EventsDeleted
		});
		array[num++] = ReportingFeatureReceiver.CreateAuditQuery(new SPAuditEventType[11]
		{
			SPAuditEventType.SecGroupCreate,
			SPAuditEventType.SecGroupDelete,
			SPAuditEventType.SecGroupMemberAdd,
			SPAuditEventType.SecGroupMemberDel,
			SPAuditEventType.SecRoleDefCreate,
			SPAuditEventType.SecRoleDefDelete,
			SPAuditEventType.SecRoleDefModify,
			SPAuditEventType.SecRoleDefBreakInherit,
			SPAuditEventType.SecRoleBindUpdate,
			SPAuditEventType.SecRoleBindInherit,
			SPAuditEventType.SecRoleBindBreakInherit
		});
		array[num++] = null;
		return array;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public AuditReport()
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
			if (m_webOwnedByThis)
			{
				m_web.Close();
			}
			m_web = null;
		}
	}

	public void StartQuery(SPSite site, Hashtable query)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (site.Audit == null)
		{
			throw new ArgumentException("site");
		}
		if (query == null)
		{
			throw new ArgumentNullException("query");
		}
		string text = query["List"] as string;
		string text2 = query["web"] as string;
		if (!string.IsNullOrEmpty(text) && string.IsNullOrEmpty(text2))
		{
			throw new ArgumentException("web");
		}
		string text3 = query["ID"] as string;
		if (!string.IsNullOrEmpty(text3) && string.IsNullOrEmpty(text))
		{
			throw new ArgumentException("ID");
		}
		if (string.IsNullOrEmpty(text2))
		{
			m_web = site.RootWeb;
		}
		else
		{
			m_web = site.OpenWeb(new Guid(text2));
			m_webOwnedByThis = true;
		}
		SPWeb web = m_web;
		SPList sPList = ((web == null || string.IsNullOrEmpty(text)) ? null : web.Lists[new Guid(text)]);
		SPListItem sPListItem = ((sPList == null || string.IsNullOrEmpty(text3)) ? null : sPList.GetItemById(int.Parse(text3, CultureInfo.InvariantCulture)));
		object obj = query["EventIds"];
		if (obj is SPAuditEventType)
		{
			obj = new SPAuditEventType[1] { (SPAuditEventType)obj };
		}
		SPAuditEventType[] array = obj as SPAuditEventType[];
		object obj2 = query["EventSources"];
		if (obj2 is string text4)
		{
			obj2 = new string[1] { text4 };
		}
		m_rgstrCustomEventSources = obj2 as string[];
		SPAuditQuery sPAuditQuery = new SPAuditQuery(site);
		sPAuditQuery.RowLimit = 2000u;
		if (sPListItem != null)
		{
			sPAuditQuery.RestrictToListItem(sPListItem);
		}
		else if (sPList != null)
		{
			sPAuditQuery.RestrictToList(sPList);
		}
		if (array != null)
		{
			for (int i = 0; i < array.Length; i++)
			{
				sPAuditQuery.AddEventRestriction(array[i]);
			}
		}
		if (m_rgstrCustomEventSources != null)
		{
			sPAuditQuery.AddEventRestriction(SPAuditEventType.Custom);
		}
		if (query.Contains("EventMask"))
		{
			SPAuditEventType[] array2 = AuditEventsFromAuditMask((SPAuditMaskType)query["EventMask"]);
			for (int j = 0; j < array2.Length; j++)
			{
				sPAuditQuery.AddEventRestriction(array2[j]);
			}
		}
		if (query.Contains("UserLogin"))
		{
			sPAuditQuery.RestrictToUser(web.SiteUsers[(string)query["UserLogin"]].ID);
		}
		if (query.Contains("RangeStart"))
		{
			sPAuditQuery.SetRangeStart((DateTime)query["RangeStart"]);
		}
		if (query.Contains("RangeEnd"))
		{
			sPAuditQuery.SetRangeEnd((DateTime)query["RangeEnd"]);
		}
		if (query.Contains("RangePreviousDays") && !query.Contains("RangeStart") && !query.Contains("RangeEnd"))
		{
			DateTime value = DateTime.Now.Subtract(new TimeSpan((int)query["RangePreviousDays"], 0, 0, 0));
			value = DateTime.SpecifyKind(value, DateTimeKind.Local);
			sPAuditQuery.SetRangeStart(value);
		}
		InitPrettyPrintInfo();
		m_site = site;
		m_siteCompatibilityLevel = m_site.CompatibilityLevel;
		m_auditQuery = sPAuditQuery;
		m_aecol = m_site.Audit.GetEntries(m_auditQuery);
	}

	public void StartReport(Hashtable parameters)
	{
		if (parameters == null)
		{
			throw new ArgumentNullException("parameters");
		}
		parameters["SiteCompatLevel"] = m_siteCompatibilityLevel;
	}

	private SPAuditEntry GetNextAuditEntry()
	{
		SPAuditEntry sPAuditEntry = null;
		while (m_aecol != null && sPAuditEntry == null)
		{
			while (m_iRowData < m_aecol.Count && sPAuditEntry == null)
			{
				sPAuditEntry = m_aecol[m_iRowData];
				m_iRowData++;
				if (sPAuditEntry != null && sPAuditEntry.Event == SPAuditEventType.Custom && !IncludeCustomEvent(sPAuditEntry))
				{
					sPAuditEntry = null;
				}
			}
			if (sPAuditEntry == null)
			{
				m_aecol = null;
				m_iRowData = 0;
				if (m_auditQuery.HasMoreItems == true)
				{
					m_aecol = m_site.Audit.GetEntries(m_auditQuery);
				}
			}
		}
		return sPAuditEntry;
	}

	public string[] GetNextDataRow()
	{
		SPAuditEntry sPAuditEntry = ((m_aePeeked != null) ? m_aePeeked : GetNextAuditEntry());
		if (sPAuditEntry == null)
		{
			m_rgstrColData = null;
		}
		else
		{
			string text = null;
			if (m_offsetEventData > 0 || (sPAuditEntry.EventData != null && sPAuditEntry.EventData.Length > 30000))
			{
				StringBuilder stringBuilder = new StringBuilder(30006);
				if (m_offsetEventData > 0)
				{
					stringBuilder.Append("...");
				}
				if (m_offsetEventData + 30000 < sPAuditEntry.EventData.Length)
				{
					stringBuilder.Append(sPAuditEntry.EventData, m_offsetEventData, 30000);
					stringBuilder.Append("...");
					m_offsetEventData += 30000;
					m_aePeeked = sPAuditEntry;
				}
				else
				{
					stringBuilder.Append(sPAuditEntry.EventData, m_offsetEventData, sPAuditEntry.EventData.Length - m_offsetEventData);
					m_offsetEventData = 0;
					m_aePeeked = null;
				}
				text = stringBuilder.ToString();
			}
			else
			{
				text = sPAuditEntry.EventData;
				m_offsetEventData = 0;
				m_aePeeked = null;
			}
			m_rgstrColData[0] = ReportBase.StrPrettyPrint(sPAuditEntry.SiteId);
			m_rgstrColData[1] = ReportBase.StrPrettyPrint(sPAuditEntry.ItemId);
			m_rgstrColData[2] = StrPrettyPrintItemType(sPAuditEntry.ItemType);
			m_rgstrColData[3] = m_prettyPrintInfo.StrPrettyPrintUserName(sPAuditEntry.UserId);
			m_rgstrColData[4] = ReportBase.StrPrettyPrint(sPAuditEntry.DocLocation);
			m_rgstrColData[5] = ReportBase.StrPrettyPrint(sPAuditEntry.Occurred);
			m_rgstrColData[6] = StrPrettyPrintEvent(sPAuditEntry.Event);
			m_rgstrColData[7] = ReportBase.StrPrettyPrint(sPAuditEntry.EventName);
			m_rgstrColData[8] = StrPrettyPrintEventSource(sPAuditEntry.EventSource);
			m_rgstrColData[9] = ReportBase.StrPrettyPrint(sPAuditEntry.SourceName);
			m_rgstrColData[10] = ReportBase.StrPrettyPrint(text);
			m_rgstrColData[11] = m_prettyPrintInfo.StrPrettyPrintAppPrincipalName(sPAuditEntry.AppPrincipalId);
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
			object[,] array = RgrgoFromEntries();
			return new object[1][,] { array };
		}
		finally
		{
			CloseWeb();
		}
	}

	protected object[,] RgrgoFromEntries()
	{
		object[,] array = new object[((m_aecol != null) ? m_aecol.Count : 0) + 1, 12];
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
		if (m_aecol != null && num < m_aecol.Count + 1)
		{
			object[,] array2 = new object[num, 12];
			Array.Copy(array, 0, array2, 0, num * (array.GetUpperBound(1) + 1));
			array = array2;
		}
		return array;
	}

	private static void WriteHeaders(object[,] rgrgo)
	{
		rgrgo[0, 0] = Utility.GetResourceString(PolicyResourceManager.Ids.AuditReportTemplate_SiteId);
		rgrgo[0, 1] = Utility.GetResourceString(PolicyResourceManager.Ids.AuditReportTemplate_ItemId);
		rgrgo[0, 2] = Utility.GetResourceString(PolicyResourceManager.Ids.AuditReportTemplate_ItemType);
		rgrgo[0, 3] = Utility.GetResourceString(PolicyResourceManager.Ids.AuditReportTemplate_UserId);
		rgrgo[0, 4] = Utility.GetResourceString(PolicyResourceManager.Ids.AuditReportTemplate_DocLocation);
		rgrgo[0, 5] = Utility.GetResourceString(PolicyResourceManager.Ids.AuditReportTemplate_Occurred);
		rgrgo[0, 6] = Utility.GetResourceString(PolicyResourceManager.Ids.AuditReportTemplate_Event);
		rgrgo[0, 7] = Utility.GetResourceString(PolicyResourceManager.Ids.AuditReportTemplate_EventName);
		rgrgo[0, 8] = Utility.GetResourceString(PolicyResourceManager.Ids.AuditReportTemplate_EventSource);
		rgrgo[0, 9] = Utility.GetResourceString(PolicyResourceManager.Ids.AuditReportTemplate_SourceName);
		rgrgo[0, 10] = Utility.GetResourceString(PolicyResourceManager.Ids.AuditReportTemplate_EventData);
		rgrgo[0, 11] = Utility.GetResourceString(PolicyResourceManager.Ids.AuditReportTemplate_AppId);
	}

	protected void InitPrettyPrintInfo()
	{
		m_prettyPrintInfo = new ReportPrettyPrintInfo(m_web);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="eventType"></param>
	protected static string StrPrettyPrintEvent(SPAuditEventType eventType)
	{
		string text = null;
		return eventType switch
		{
			SPAuditEventType.CheckOut => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventCheckOut), 
			SPAuditEventType.CheckIn => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventCheckIn), 
			SPAuditEventType.View => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventView), 
			SPAuditEventType.Delete => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventDelete), 
			SPAuditEventType.Update => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventUpdate), 
			SPAuditEventType.FileFragmentWrite => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventFileFragmentWrite), 
			SPAuditEventType.ProfileChange => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventProfileChange), 
			SPAuditEventType.ChildDelete => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventChildDelete), 
			SPAuditEventType.SchemaChange => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventSchemaChange), 
			SPAuditEventType.Undelete => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventUndelete), 
			SPAuditEventType.Workflow => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventWorkflow), 
			SPAuditEventType.Copy => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventCopy), 
			SPAuditEventType.Move => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventMove), 
			SPAuditEventType.AuditMaskChange => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventAuditMaskChange), 
			SPAuditEventType.Search => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventSearch), 
			SPAuditEventType.ChildMove => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventChildMove), 
			SPAuditEventType.SecGroupCreate => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventSecGroupCreate), 
			SPAuditEventType.SecGroupDelete => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventSecGroupDelete), 
			SPAuditEventType.SecGroupMemberAdd => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventSecGroupMemberAdd), 
			SPAuditEventType.SecGroupMemberDel => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventSecGroupMemberDel), 
			SPAuditEventType.SecRoleDefCreate => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventSecRoleDefCreate), 
			SPAuditEventType.SecRoleDefDelete => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventSecRoleDefDelete), 
			SPAuditEventType.SecRoleDefModify => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventSecRoleDefModify), 
			SPAuditEventType.SecRoleDefBreakInherit => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventSecRoleDefBreakInherit), 
			SPAuditEventType.SecRoleBindUpdate => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventSecRoleBindUpdate), 
			SPAuditEventType.SecRoleBindInherit => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventSecRoleBindInherit), 
			SPAuditEventType.SecRoleBindBreakInherit => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventSecRoleBindBreakInherit), 
			SPAuditEventType.EventsDeleted => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventEventsDeleted), 
			SPAuditEventType.AppPermissionGrant => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventAppPermissionGrant), 
			SPAuditEventType.AppPermissionDelete => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventAppPermissionDelete), 
			SPAuditEventType.Custom => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventCustom), 
			_ => eventType.ToString(), 
		};
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="itemType"></param>
	protected static string StrPrettyPrintItemType(SPAuditItemType itemType)
	{
		string text = null;
		return itemType switch
		{
			SPAuditItemType.Document => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_ItemTypeDocument), 
			SPAuditItemType.ListItem => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_ItemTypeListItem), 
			SPAuditItemType.List => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_ItemTypeList), 
			SPAuditItemType.Folder => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_ItemTypeFolder), 
			SPAuditItemType.Web => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_ItemTypeWeb), 
			SPAuditItemType.Site => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_ItemTypeSite), 
			_ => itemType.ToString(), 
		};
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="locationType"></param>
	protected static string StrPrettyPrintLocationType(SPAuditLocationType locationType)
	{
		string text = null;
		return locationType switch
		{
			SPAuditLocationType.Invalid => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_LocationTypeInvalid), 
			SPAuditLocationType.Url => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_LocationTypeUrl), 
			SPAuditLocationType.ClientLocation => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_LocationTypeClientLocation), 
			_ => locationType.ToString(), 
		};
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="eventSource"></param>
	protected static string StrPrettyPrintEventSource(SPAuditEventSource eventSource)
	{
		string text = null;
		return eventSource switch
		{
			SPAuditEventSource.SharePoint => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventSourceSharePoint), 
			SPAuditEventSource.ObjectModel => Utility.GetResourceString(PolicyResourceManager.Ids.AuditingShared_EventSourceObjectModel), 
			_ => eventSource.ToString(), 
		};
	}

	/// <summary>Collates a mask that contains the specified actions and events on which to report.</summary>
	/// <param name="flags">An SPAuditMaskType object that encodes in a bitwise fashion the events and actions that to report.</param>
	public static SPAuditEventType[] AuditEventsFromAuditMask(SPAuditMaskType flags)
	{
		Hashtable hashtable = new Hashtable();
		if ((flags & SPAuditMaskType.CheckOut) != SPAuditMaskType.None)
		{
			hashtable[SPAuditEventType.CheckOut] = SPAuditEventType.CheckOut;
		}
		if ((flags & SPAuditMaskType.CheckIn) != SPAuditMaskType.None)
		{
			hashtable[SPAuditEventType.CheckIn] = SPAuditEventType.CheckIn;
		}
		if ((flags & SPAuditMaskType.View) != SPAuditMaskType.None)
		{
			hashtable[SPAuditEventType.View] = SPAuditEventType.View;
		}
		if ((flags & SPAuditMaskType.Delete) != SPAuditMaskType.None)
		{
			hashtable[SPAuditEventType.Delete] = SPAuditEventType.Delete;
		}
		if ((flags & SPAuditMaskType.Update) != SPAuditMaskType.None)
		{
			hashtable[SPAuditEventType.Update] = SPAuditEventType.Update;
			hashtable[SPAuditEventType.FileFragmentWrite] = SPAuditEventType.FileFragmentWrite;
		}
		if ((flags & SPAuditMaskType.ProfileChange) != SPAuditMaskType.None)
		{
			hashtable[SPAuditEventType.ProfileChange] = SPAuditEventType.ProfileChange;
		}
		if ((flags & SPAuditMaskType.ChildDelete) != SPAuditMaskType.None)
		{
			hashtable[SPAuditEventType.ChildDelete] = SPAuditEventType.ChildDelete;
		}
		if ((flags & SPAuditMaskType.SchemaChange) != SPAuditMaskType.None)
		{
			hashtable[SPAuditEventType.SchemaChange] = SPAuditEventType.SchemaChange;
		}
		if ((flags & SPAuditMaskType.SecurityChange) != SPAuditMaskType.None)
		{
			hashtable[SPAuditEventType.SecGroupCreate] = SPAuditEventType.SecGroupCreate;
			hashtable[SPAuditEventType.SecGroupDelete] = SPAuditEventType.SecGroupDelete;
			hashtable[SPAuditEventType.SecGroupMemberAdd] = SPAuditEventType.SecGroupMemberAdd;
			hashtable[SPAuditEventType.SecGroupMemberDel] = SPAuditEventType.SecGroupMemberDel;
			hashtable[SPAuditEventType.SecRoleDefCreate] = SPAuditEventType.SecRoleDefCreate;
			hashtable[SPAuditEventType.SecRoleDefDelete] = SPAuditEventType.SecRoleDefDelete;
			hashtable[SPAuditEventType.SecRoleDefModify] = SPAuditEventType.SecRoleDefModify;
			hashtable[SPAuditEventType.SecRoleDefBreakInherit] = SPAuditEventType.SecRoleDefBreakInherit;
			hashtable[SPAuditEventType.SecRoleBindUpdate] = SPAuditEventType.SecRoleBindUpdate;
			hashtable[SPAuditEventType.SecRoleBindInherit] = SPAuditEventType.SecRoleBindInherit;
			hashtable[SPAuditEventType.SecRoleBindBreakInherit] = SPAuditEventType.SecRoleBindBreakInherit;
			hashtable[SPAuditEventType.AppPermissionGrant] = SPAuditEventType.AppPermissionGrant;
			hashtable[SPAuditEventType.AppPermissionDelete] = SPAuditEventType.AppPermissionDelete;
		}
		if ((flags & SPAuditMaskType.Undelete) != SPAuditMaskType.None)
		{
			hashtable[SPAuditEventType.Undelete] = SPAuditEventType.Undelete;
		}
		if ((flags & SPAuditMaskType.Copy) != SPAuditMaskType.None)
		{
			hashtable[SPAuditEventType.Copy] = SPAuditEventType.Copy;
		}
		if ((flags & SPAuditMaskType.Move) != SPAuditMaskType.None)
		{
			hashtable[SPAuditEventType.Move] = SPAuditEventType.Move;
		}
		if ((flags & SPAuditMaskType.All) == SPAuditMaskType.All)
		{
			hashtable[SPAuditEventType.Custom] = SPAuditEventType.Custom;
			hashtable[SPAuditEventType.EventsDeleted] = SPAuditEventType.EventsDeleted;
			hashtable[SPAuditEventType.AuditMaskChange] = SPAuditEventType.AuditMaskChange;
		}
		SPAuditEventType[] array = new SPAuditEventType[hashtable.Count];
		IDictionaryEnumerator enumerator = hashtable.GetEnumerator();
		int num = 0;
		while (enumerator.MoveNext())
		{
			array[num] = (SPAuditEventType)enumerator.Key;
			num++;
		}
		return array;
	}

	private bool IncludeCustomEvent(SPAuditEntry ae)
	{
		bool result = true;
		if (m_rgstrCustomEventSources != null)
		{
			int num = 0;
			for (num = 0; num < m_rgstrCustomEventSources.Length && !(ae.SourceName == m_rgstrCustomEventSources[num]); num++)
			{
			}
			if (num >= m_rgstrCustomEventSources.Length)
			{
				result = false;
			}
		}
		return result;
	}
}
