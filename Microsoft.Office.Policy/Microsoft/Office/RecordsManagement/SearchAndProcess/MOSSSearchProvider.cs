using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.DocumentManagement;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.RecordsManagement.SearchAndProcess;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class MOSSSearchProvider : ISearchProvider2, ISearchProvider
{
	private class MOSSSearchPagingEnumerator : ISearchEnumerator, IEnumerator
	{
		private const int DefaultPageSize = 3000;

		private const string SearchPathKey = "Path";

		private const string SearchDocIdKey = "DocId";

		private const string SharePointSearchPagingConstraintKey = "IndexDocId";

		private const string AppendPagingConstraintFormat = "({0}) AND ({1})";

		private const string PagingConstraintFormat = "({0}>{1})";

		private static readonly string SearchDocIdSortConstraint = '[' + "DocId" + ']';

		private ISearchParameters searchParameters;

		private SPWeb targetWeb;

		private IEnumerator<ResultTable> currentResultTableEnumerator;

		private ResultTable currentResultTable;

		private DataColumn pathColumn;

		private DataColumn docIdColumn;

		private bool customSearch;

		private long lastDocId = -1L;

		private List<DataColumn> customSearchColumns = new List<DataColumn>();

		public bool IsNull
		{
			get
			{
				if (currentResultTableEnumerator == null)
				{
					throw new InvalidOperationException("must call MoveNext() before accessing IsNull property");
				}
				if (currentResultTable == null)
				{
					throw new InvalidOperationException("this enumerator has moved past the end of the collection");
				}
				return currentResultTable.IsDBNull(pathColumn.Ordinal);
			}
		}

		public object Current
		{
			get
			{
				if (currentResultTableEnumerator == null)
				{
					throw new InvalidOperationException("must call MoveNext() before accessing Current property");
				}
				if (currentResultTable == null)
				{
					throw new InvalidOperationException("this enumerator has moved past the end of the collection");
				}
				if (!customSearch)
				{
					return currentResultTable.GetString(pathColumn.Ordinal);
				}
				Dictionary<string, object> dictionary = new Dictionary<string, object>();
				foreach (DataColumn customSearchColumn in customSearchColumns)
				{
					dictionary[customSearchColumn.Caption] = GetColumnValue(currentResultTable, customSearchColumn);
				}
				return dictionary;
			}
		}

		internal MOSSSearchPagingEnumerator(ISearchParameters param, SPWeb web)
		{
			this.searchParameters = param;
			targetWeb = web;
			ISearchParameters3 searchParameters = this.searchParameters as ISearchParameters3;
			customSearch = searchParameters != null && searchParameters.SearchProperties != null && searchParameters.SearchProperties.Any();
		}

		public bool MoveNext()
		{
			bool flag = false;
			while (currentResultTable == null || !currentResultTable.Read())
			{
				currentResultTable = null;
				if (currentResultTableEnumerator == null || !currentResultTableEnumerator.MoveNext())
				{
					if (flag)
					{
						return false;
					}
					using (KeywordQuery keywordQuery = new KeywordQuery(targetWeb.Site))
					{
						PopulateKeywordQueryfromSearchParameters(keywordQuery);
						SearchExecutor searchExecutor = new SearchExecutor();
						ResultTableCollection resultTableCollection = null;
						if (SPContext.Current == null || SPContext.Current.Web == null)
						{
							ULS.SendTraceTag(7136928u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "MOSSSearchProvider using searchExecutor.ExecuteQuery", null);
							resultTableCollection = searchExecutor.ExecuteQuery(keywordQuery);
						}
						else
						{
							ULS.SendTraceTag(7136929u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "MOSSSearchProvider using searchExecutor.ExecuteQuery_Client", null);
							resultTableCollection = searchExecutor.ExecuteQuery_Client(keywordQuery);
						}
						IEnumerable<ResultTable> enumerable = resultTableCollection.Filter("TableType", KnownTableTypes.RelevantResults);
						if (enumerable == null)
						{
							return false;
						}
						currentResultTableEnumerator = enumerable.GetEnumerator();
						flag = true;
					}
					continue;
				}
				currentResultTable = currentResultTableEnumerator.Current;
				foreach (DataColumn column in currentResultTable.Table.Columns)
				{
					switch (column.Caption)
					{
					case "Path":
						pathColumn = column;
						break;
					case "DocId":
						docIdColumn = column;
						break;
					}
					if (customSearch)
					{
						ISearchParameters3 searchParameters = this.searchParameters as ISearchParameters3;
						if (searchParameters.SearchProperties.Any((string p) => p.Equals(column.Caption, StringComparison.InvariantCultureIgnoreCase)))
						{
							customSearchColumns.Add(column);
						}
					}
				}
			}
			lastDocId = currentResultTable.GetInt64(docIdColumn.Ordinal);
			return true;
		}

		private static object GetColumnValue(ResultTable table, DataColumn column)
		{
			Type dataType = column.DataType;
			int ordinal = column.Ordinal;
			if (dataType == typeof(string))
			{
				return table.GetString(ordinal);
			}
			if (dataType == typeof(bool))
			{
				return table.GetBoolean(ordinal);
			}
			if (dataType == typeof(int))
			{
				return table.GetInt32(ordinal);
			}
			if (dataType == typeof(long))
			{
				return table.GetInt64(ordinal);
			}
			if (dataType == typeof(Guid))
			{
				return table.GetGuid(ordinal);
			}
			if (dataType == typeof(DateTime))
			{
				return table.GetDateTimeUtc(ordinal);
			}
			if (dataType == typeof(double))
			{
				return table.GetDouble(ordinal);
			}
			if (dataType == typeof(float))
			{
				return table.GetFloat(ordinal);
			}
			if (dataType == typeof(decimal))
			{
				return table.GetDecimal(ordinal);
			}
			throw new NotSupportedException("Column Type is not supported: " + dataType);
		}

		public void Reset()
		{
			lastDocId = -1L;
			if (pathColumn != null)
			{
				pathColumn.Dispose();
				pathColumn = null;
			}
			if (docIdColumn != null)
			{
				docIdColumn.Dispose();
				docIdColumn = null;
			}
			if (currentResultTable != null)
			{
				currentResultTable = null;
			}
			if (currentResultTableEnumerator != null)
			{
				currentResultTableEnumerator.Dispose();
				currentResultTableEnumerator = null;
			}
			if (customSearchColumns != null)
			{
				customSearchColumns.ForEach(delegate(DataColumn p)
				{
					p.Dispose();
				});
				customSearchColumns.Clear();
			}
		}

		private void PopulateKeywordQueryfromSearchParameters(KeywordQuery searchQuery)
		{
			if (currentResultTableEnumerator == null)
			{
				searchQuery.QueryText = this.searchParameters.KeywordQuery;
			}
			else
			{
				string text = string.Format(CultureInfo.InvariantCulture, "({0}>{1})", new object[2] { "IndexDocId", lastDocId });
				if (string.IsNullOrEmpty(this.searchParameters.KeywordQuery))
				{
					searchQuery.QueryText = text;
				}
				else
				{
					searchQuery.QueryText = string.Format(CultureInfo.InvariantCulture, "({0}) AND ({1})", new object[2]
					{
						this.searchParameters.KeywordQuery,
						text
					});
				}
			}
			StringBuilder stringBuilder = new StringBuilder();
			if (!string.IsNullOrEmpty(this.searchParameters.Scope))
			{
				string[] array = this.searchParameters.Scope.Split(',');
				string[] array2 = array;
				foreach (string value in array2)
				{
					stringBuilder.Append(" scope:\"");
					stringBuilder.Append(value);
					stringBuilder.Append('"');
				}
			}
			if (!string.IsNullOrEmpty(this.searchParameters.ContextualScopeUrl))
			{
				stringBuilder.Append(" site:\"");
				stringBuilder.Append(this.searchParameters.ContextualScopeUrl);
				stringBuilder.Append('"');
			}
			if (this.searchParameters is ISearchParameters2 searchParameters && !string.IsNullOrEmpty(searchParameters.ContextualScopePath))
			{
				stringBuilder.Append(" path:\"");
				stringBuilder.Append(searchParameters.ContextualScopePath);
				stringBuilder.Append('"');
			}
			searchQuery.HiddenConstraints = stringBuilder.ToString();
			searchQuery.TrimDuplicates = this.searchParameters.TrimDuplicates;
			searchQuery.EnableStemming = this.searchParameters.EnableStemming;
			searchQuery.IgnoreAllNoiseQuery = this.searchParameters.NoiseIgnored;
			searchQuery.QueryProperties.MaxRowLimit = 3000;
			searchQuery.RowLimit = 3000;
			CultureInfo cultureInfo = null;
			ISearchParameters3 searchParameters2 = this.searchParameters as ISearchParameters3;
			if (searchParameters2 != null)
			{
				if (searchParameters2.PageSize > 0)
				{
					searchQuery.QueryProperties.MaxRowLimit = searchParameters2.PageSize;
					searchQuery.RowLimit = searchParameters2.PageSize;
				}
				searchQuery.EnableQueryRules = searchParameters2.EnableQueryRules;
				searchQuery.Properties["EnableStacking"] = searchParameters2.EnableResultTableStacking;
				if (searchParameters2.LCID.HasValue)
				{
					cultureInfo = new CultureInfo(searchParameters2.LCID.Value);
				}
			}
			if (cultureInfo == null)
			{
				cultureInfo = new CultureInfo((int)targetWeb.Language);
			}
			searchQuery.Culture = cultureInfo;
			if (customSearch)
			{
				foreach (string searchProperty in searchParameters2.SearchProperties)
				{
					searchQuery.SelectProperties.Add(searchProperty);
				}
			}
			else
			{
				searchQuery.SelectProperties.Add("Path");
				searchQuery.SelectProperties.Add("DocId");
			}
			searchQuery.SortList.Add(SearchDocIdSortConstraint, SortDirection.Ascending);
		}
	}

	public ISearchEnumerator PerformSearch(ISearchParameters param, SPWeb web)
	{
		if (param == null)
		{
			throw new ArgumentNullException("param");
		}
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		return new MOSSSearchPagingEnumerator(param, web);
	}

	public string GetSearchPageUrl(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		string additionalNodes = "/_layouts/OSSSearchResults.aspx";
		return SPUrlUtility.CombineUrl(web.Url, additionalNodes);
	}

	public DataTable GetCrawledUrls(SPSite site, bool getCountOnly, long maxRows, string queryString, bool isLike, int contentSourceID, int errorLevel, int errorID, DateTime startDateTime, DateTime endDateTime)
	{
		SearchServiceApplicationProxy searchApplicationProxy = Microsoft.Office.DocumentManagement.CommonUtility.GetSearchApplicationProxy(site);
		return searchApplicationProxy.GetCrawledUrls(null, getCountOnly, maxRows, queryString, isLike, contentSourceID, errorLevel, errorID, startDateTime, endDateTime);
	}
}
