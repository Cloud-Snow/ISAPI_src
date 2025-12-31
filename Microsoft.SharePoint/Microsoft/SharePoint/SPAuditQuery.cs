using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Defines a query of the audit entries of the SharePoint database. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPAuditQuery
{
	private List<SPAuditEventType> m_alEvents;

	private SPList m_list;

	private SPListItem m_listItem;

	private DateTime m_dtStart;

	private DateTime m_dtEnd;

	private int m_userId;

	private SPSite m_site;

	private uint m_RowLimit;

	private bool? m_hasMoreItems;

	internal SPSite Site => m_site;

	internal bool IsSetEvents => m_alEvents.Count > 0;

	internal List<SPAuditEventType> Events => m_alEvents;

	internal bool IsSetListItemId => m_listItem != null;

	internal Guid ListItemId
	{
		get
		{
			if (!IsSetListItemId)
			{
				return Guid.Empty;
			}
			return m_listItem.UniqueId;
		}
	}

	internal bool IsSetListId => m_list != null;

	internal string DirName
	{
		get
		{
			if (!IsSetListId)
			{
				return null;
			}
			return m_list.ParentWeb.GetServerRelativeUrlFromUrl(m_list.RootFolderUrl).TrimStart('/');
		}
	}

	internal bool IsSetStartTime => m_dtStart != DateTime.MinValue;

	internal DateTime StartTime => m_dtStart;

	internal bool IsSetEndTime => m_dtEnd != DateTime.MaxValue;

	internal DateTime EndTime => m_dtEnd;

	internal bool IsSetUser => m_userId != -1;

	internal int User => m_userId;

	public uint RowLimit
	{
		get
		{
			return m_RowLimit;
		}
		set
		{
			m_RowLimit = value;
		}
	}

	public bool? HasMoreItems => m_hasMoreItems;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPAuditQuery" /> class. </summary>
	/// <param name="site">An <see cref="T:Microsoft.SharePoint.SPSite" /> object that identifies the outermost scope of the query. </param>
	public SPAuditQuery(SPSite site)
	{
		m_alEvents = new List<SPAuditEventType>();
		m_dtStart = DateTime.MinValue;
		m_dtEnd = DateTime.MaxValue;
		m_userId = -1;
		m_site = site;
		m_RowLimit = 2147483647u;
	}

	/// <summary>Restricts the query to the specified type of event and other event types that were specified with other calls to this method. </summary>
	/// <param name="eventId">An <see cref="T:Microsoft.SharePoint.SPAuditEventType" /> object that specifies one of the types of events for which the query returns audit entries.</param>
	public void AddEventRestriction(SPAuditEventType eventId)
	{
		if (!m_alEvents.Contains(eventId))
		{
			m_alEvents.Add(eventId);
		}
	}

	/// <summary>Restricts the query to events that are relevant to the specified list item. </summary>
	/// <param name="listItem">An <see cref="T:Microsoft.SharePoint.SPListItem" /> object that identifies the item whose audit events are included in the query.</param>
	public void RestrictToListItem(SPListItem listItem)
	{
		m_listItem = listItem;
		m_list = listItem.ParentList;
	}

	/// <summary>Restricts the query to events relevant to the specified list. </summary>
	/// <param name="list">An <see cref="T:Microsoft.SharePoint.SPList" /> object that identifies the list whose audit events are included in the query.</param>
	public void RestrictToList(SPList list)
	{
		if (m_list != list)
		{
			m_listItem = null;
			m_list = list;
		}
	}

	/// <summary>Restricts the query to events relevant to the specified user. </summary>
	/// <param name="userId">The site ID number of the user.</param>
	public void RestrictToUser(int userId)
	{
		m_userId = userId;
	}

	/// <summary>Sets, in conjunction with <see cref="M:Microsoft.SharePoint.SPAuditQuery.SetRangeEnd(System.DateTime)" />, the range of time to which the query applies. </summary>
	/// <param name="start">The start time of the range.</param>
	public void SetRangeStart(DateTime start)
	{
		if (start.Kind == DateTimeKind.Local)
		{
			start = start.ToUniversalTime();
		}
		if (start > m_dtEnd)
		{
			throw new ArgumentException();
		}
		m_dtStart = start;
	}

	/// <summary>Sets, in conjunction with <see cref="M:Microsoft.SharePoint.SPAuditQuery.SetRangeStart(System.DateTime)" />, the range of time to which the query applies. </summary>
	/// <param name="end">The end time of the range.</param>
	public void SetRangeEnd(DateTime end)
	{
		if (end.Kind == DateTimeKind.Local)
		{
			end = end.ToUniversalTime();
		}
		if (end < m_dtStart)
		{
			throw new ArgumentException();
		}
		m_dtEnd = end;
	}

	internal void SetHasMoreItems(bool hasMoreItems, DateTime resume)
	{
		m_hasMoreItems = hasMoreItems;
		if (hasMoreItems)
		{
			if (resume <= m_dtStart)
			{
				throw new ArgumentException("resume");
			}
			SetRangeStart(resume);
		}
	}
}
