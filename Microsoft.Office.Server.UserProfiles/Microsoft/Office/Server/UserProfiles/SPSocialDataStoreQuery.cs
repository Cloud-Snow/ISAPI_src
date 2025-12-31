using System.Collections.Generic;
using System.Globalization;
using System.Text;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal sealed class SPSocialDataStoreQuery
{
	private const string ContentTypeBeginsWith = "<BeginsWith><FieldRef Name=\"ContentTypeId\"/><Value Type=\"ContentTypeId\">{0}</Value></BeginsWith>";

	private const string OrderByFieldFmt = "<FieldRef Name=\"{0}\" Ascending=\"{1}\" />";

	private const string OrderByFmt = "{0}<OrderBy>{1}</OrderBy>";

	private const string OrFmt = "<Or>{0}{1}</Or>";

	private const string AndFmt = "<And>{0}{1}</And>";

	private const string WhereFmt = "<Where>{0}</Where>";

	private const string FieldRefFmt = "<FieldRef Name=\"{0}\" />";

	private const string RecursiveViewAttribs = "Scope=\"Recursive\"";

	private const string RecursiveAllViewAttribs = "Scope=\"RecursiveAll\"";

	private Dictionary<string, string> m_queries;

	private List<string> m_fields;

	private List<string> m_orderBy;

	private bool m_viewFieldsOnly;

	private SPList m_list;

	private bool m_recursiveAll;

	private int? rowLimit;

	internal int? RowLimit
	{
		get
		{
			return rowLimit;
		}
		set
		{
			rowLimit = value;
		}
	}

	internal bool RecursiveAll
	{
		get
		{
			return m_recursiveAll;
		}
		set
		{
			m_recursiveAll = value;
		}
	}

	internal bool ViewFieldsOnly
	{
		get
		{
			return m_viewFieldsOnly;
		}
		set
		{
			m_viewFieldsOnly = value;
		}
	}

	internal IEnumerable<string> Fields => m_fields;

	internal IEnumerable<string> OrderBy => m_orderBy;

	internal string QueryString
	{
		get
		{
			string text = string.Empty;
			bool flag = true;
			foreach (string value in m_queries.Values)
			{
				text = ((!flag) ? string.Format(CultureInfo.InvariantCulture, "<Or>{0}{1}</Or>", new object[2] { value, text }) : value);
				flag = false;
			}
			text = string.Format(CultureInfo.InvariantCulture, "<Where>{0}</Where>", new object[1] { text });
			if (m_orderBy.Count > 0)
			{
				StringBuilder stringBuilder = new StringBuilder();
				foreach (string item in m_orderBy)
				{
					stringBuilder.Append(item);
				}
				text = string.Format(CultureInfo.InvariantCulture, "{0}<OrderBy>{1}</OrderBy>", new object[2]
				{
					text,
					stringBuilder.ToString()
				});
			}
			return text;
		}
	}

	internal string ViewFields
	{
		get
		{
			StringBuilder stringBuilder = new StringBuilder();
			foreach (string field in m_fields)
			{
				stringBuilder.AppendFormat("<FieldRef Name=\"{0}\" />", field);
			}
			return stringBuilder.ToString();
		}
	}

	internal SPSocialDataStoreQuery(SPList list)
	{
		m_list = list;
		Reset();
	}

	internal void Reset()
	{
		m_queries = new Dictionary<string, string>();
		m_fields = new List<string>();
		m_orderBy = new List<string>();
		m_recursiveAll = false;
		m_viewFieldsOnly = false;
	}

	internal void AddOrderBy(string field, bool ascending)
	{
		string item = string.Format(CultureInfo.InvariantCulture, "<FieldRef Name=\"{0}\" Ascending=\"{1}\" />", new object[2]
		{
			field,
			ascending.ToString()
		});
		m_orderBy.Add(item);
	}

	internal void AddToQuery(string contentType, string[] fields)
	{
		if (!m_queries.ContainsKey(contentType))
		{
			m_queries.Add(contentType, string.Format(CultureInfo.InvariantCulture, "<BeginsWith><FieldRef Name=\"ContentTypeId\"/><Value Type=\"ContentTypeId\">{0}</Value></BeginsWith>", new object[1] { contentType }));
		}
		if (fields == null)
		{
			return;
		}
		foreach (string text in fields)
		{
			if (!m_fields.Contains(text) && m_list.Fields.ContainsFieldWithStaticName(text))
			{
				m_fields.Add(text);
			}
		}
	}

	internal void AddToQuery(string contentType, string[] fields, string filterFmt, params object[] filterArgs)
	{
		AddToQuery(contentType, fields);
		string text = string.Format(CultureInfo.InvariantCulture, filterFmt, filterArgs);
		m_queries[contentType] = string.Format(CultureInfo.InvariantCulture, "<And>{0}{1}</And>", new object[2]
		{
			text,
			m_queries[contentType]
		});
	}

	internal SPListItemCollection GetItems()
	{
		using (new SPMonitoredScope("SPSocialDataStoreQuery.GetItems()"))
		{
			SPQuery query = GetQuery();
			return m_list.GetItems(query);
		}
	}

	internal SPListItem GetSingleResult()
	{
		SPListItemCollection items = GetItems();
		if (items.Count > 0)
		{
			return items[0];
		}
		return null;
	}

	private SPQuery GetQuery()
	{
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = QueryString;
		if (RowLimit.HasValue && RowLimit.HasValue && RowLimit.Value > 0)
		{
			sPQuery.RowLimit = checked((uint)rowLimit.Value);
		}
		sPQuery.ViewFields = ViewFields;
		sPQuery.ViewFieldsOnly = ViewFieldsOnly;
		if (m_recursiveAll)
		{
			sPQuery.ViewAttributes = "Scope=\"RecursiveAll\"";
		}
		else
		{
			sPQuery.ViewAttributes = "Scope=\"Recursive\"";
		}
		return sPQuery;
	}
}
