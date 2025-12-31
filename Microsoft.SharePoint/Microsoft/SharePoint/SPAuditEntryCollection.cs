using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Provides a container for <see cref="T:Microsoft.SharePoint.SPAuditEntry" /> objects.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPAuditEntryCollection : SPBaseCollection
{
	private bool m_fNeedToFetch;

	private SPAuditQuery m_query;

	private List<SPAuditEntry> alEntries;

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.SPAuditEntry" /> object at the specified index in the collection. In C#, this property is the indexer for the <see cref="T:Microsoft.SharePoint.SPAuditEntryCollection" /> class.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.SPAuditEntry" /> object at the specified index in the collection.</returns>
	/// <param name="index">An <see cref="T:System.Int32" /> that specifies the index.</param>
	public SPAuditEntry this[int index]
	{
		get
		{
			EnsureAuditData();
			if (index < 0 || index >= alEntries.Count)
			{
				throw new ArgumentOutOfRangeException();
			}
			return alEntries[index];
		}
	}

	internal override bool IsDirty => m_fNeedToFetch;

	/// <summary>Gets the total number of <see cref="T:Microsoft.SharePoint.SPAuditEntry" /> objects in the collection.</summary>
	/// <returns>An <see cref="T:System.Int32" /> that represents the total number of items in the collection.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			EnsureAuditData();
			return alEntries.Count;
		}
	}

	internal SPAuditEntryCollection(SPAuditQuery query)
	{
		m_fNeedToFetch = true;
		m_query = query;
		alEntries = new List<SPAuditEntry>((int)Math.Min(query.RowLimit, 256u));
	}

	internal override object ItemAtIndex(int index)
	{
		return this[index];
	}

	/// <summary>Copies the items in the <see cref="T:Microsoft.SharePoint.SPAuditEntryCollection" /> into the specified array beginning at the specified point.</summary>
	/// <param name="array">The target array</param>
	/// <param name="index">The point in the target array where insertion of the <see cref="T:Microsoft.SharePoint.SPAuditEntry" /> items should begin. </param>
	public void CopyTo(SPAuditEntry[] array, int index)
	{
		if (array.Rank != 1 || Count + index > array.Length)
		{
			throw new ArgumentException(SPResource.GetString("AuditingArgumentException", "array", "CopyTo"));
		}
		for (int i = 0; i < Count; i++)
		{
			array[index + i] = ItemAtIndex(i) as SPAuditEntry;
		}
	}

	internal override void Undirty()
	{
		EnsureAuditData();
	}

	private void EnsureAuditData()
	{
		if (!m_fNeedToFetch)
		{
			return;
		}
		if (m_query.RowLimit == 0 || m_query.RowLimit > int.MaxValue)
		{
			throw new ArgumentException(SPResource.GetString("AuditingQueryRowLimitOutOfRange"));
		}
		if (m_query.HasMoreItems == false)
		{
			throw new InvalidOperationException();
		}
		if (!m_query.Site.RootWeb.CurrentUser.IsSiteAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		bool flag = m_query.RowLimit < int.MaxValue;
		int num;
		int num2;
		if (flag)
		{
			num = (int)m_query.RowLimit;
			num2 = num + 1;
		}
		else
		{
			num2 = (int)m_query.RowLimit;
			num = num2;
		}
		StringBuilder stringBuilder = null;
		if (m_query.IsSetEvents)
		{
			List<SPAuditEventType> events = m_query.Events;
			stringBuilder = new StringBuilder(events.Count * 11);
			for (int i = 0; i < events.Count; i++)
			{
				stringBuilder.Append(((int)events[i]).ToString(CultureInfo.InvariantCulture));
				if (i < events.Count - 1)
				{
					stringBuilder.Append(",");
				}
			}
		}
		using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetAuditEntries(num2, m_query.Site.ID, StartTime: m_query.IsSetStartTime ? new DateTime?(m_query.StartTime) : ((DateTime?)null), EndTime: m_query.IsSetEndTime ? new DateTime?(m_query.EndTime) : ((DateTime?)null), EventCSV: m_query.IsSetEvents ? stringBuilder.ToString() : null, UserId: m_query.IsSetUser ? new int?(m_query.User) : ((int?)null), ItemId: m_query.IsSetListItemId ? new Guid?(m_query.ListItemId) : ((Guid?)null), DirName: (!m_query.IsSetListItemId && m_query.IsSetListId) ? m_query.DirName : null))
		{
			using SqlDataReader sqlDataReader = m_query.Site.SqlSession.ExecuteReader(sPSqlCommand);
			DateTime dateTime = DateTime.MaxValue;
			while (sqlDataReader.Read())
			{
				SPAuditEntry sPAuditEntry = ParseDataReaderRow(sqlDataReader);
				if (alEntries.Count < num)
				{
					alEntries.Add(sPAuditEntry);
					continue;
				}
				if (!flag)
				{
					break;
				}
				if (alEntries[0].Occurred == sPAuditEntry.Occurred)
				{
					throw new ArgumentException("RowLimit");
				}
				int num3 = alEntries.Count - 1;
				while (alEntries[num3].Occurred == sPAuditEntry.Occurred)
				{
					alEntries.RemoveAt(num3);
					num3--;
				}
				dateTime = alEntries[num3].Occurred;
				break;
			}
			if (flag)
			{
				m_query.SetHasMoreItems(dateTime < DateTime.MaxValue, dateTime);
			}
		}
		m_fNeedToFetch = false;
	}

	private static SPAuditEntry ParseDataReaderRow(SqlDataReader dr)
	{
		return new SPAuditEntry(dr.GetGuid(0), dr.GetGuid(1), (SPAuditItemType)dr.GetInt16(2), dr.IsDBNull(3) ? (-1) : dr.GetInt32(3), dr.IsDBNull(4) ? null : dr.GetString(4), dr.IsDBNull(5) ? null : dr.GetString(5), dr.IsDBNull(6) ? null : dr.GetString(6), dr.IsDBNull(7) ? SPAuditLocationType.Invalid : ((SPAuditLocationType)dr.GetByte(7)), dr.GetDateTime(8), (SPAuditEventType)dr.GetInt32(9), dr.IsDBNull(10) ? null : dr.GetString(10), (SPAuditEventSource)dr.GetByte(11), dr.IsDBNull(12) ? null : dr.GetString(12), dr.IsDBNull(13) ? null : dr.GetString(13), dr.IsDBNull(14) ? ((int?)null) : new int?(dr.GetInt32(14)));
	}

	/// <summary>Gets every <see cref="T:Microsoft.SharePoint.SPAuditEntry" /> in the collection expressed in XML.</summary>
	/// <returns>An XML <see cref="T:System.String" /> that represents all the event records in the database.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		StringBuilder stringBuilder = new StringBuilder("<AuditData>");
		for (int i = 0; i < alEntries.Count; i++)
		{
			stringBuilder.Append(alEntries[i].ToString());
		}
		stringBuilder.Append("</AuditData>");
		return stringBuilder.ToString();
	}
}
