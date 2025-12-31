using System;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Search;

/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. The Enterprise Search query object model is implemented in the <see cref="N:Microsoft.Office.Server.Search.Query" /> namespace.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class QueryProvider
{
	private string _strAppName;

	private int _maxRows;

	private int _startRow;

	private int _timeout;

	private bool _ignoreNoiseOnly;

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. The Enterprise Search Query object model is implemented in the <see cref="N:Microsoft.Office.Server.Search.Query" /> namespace.</summary>
	/// <param name="strAppName">This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</param>
	public QueryProvider(string strAppName)
	{
		_strAppName = strAppName;
		_maxRows = 10;
		_ignoreNoiseOnly = true;
		_timeout = 10000;
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. The Enterprise Search in Microsoft Office SharePoint Server 2007 query object model is implemented in the <see cref="N:Microsoft.Office.Server.Search.Query" /> namespace.</summary>
	/// <param name="strPropertyName">This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</param>
	/// <param name="strPropertyValue">This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</param>
	public void SetProperty(string strPropertyName, string strPropertyValue)
	{
		if (string.Equals(strPropertyName, "Maximum Rows", StringComparison.InvariantCultureIgnoreCase))
		{
			_maxRows = Convert.ToInt32(strPropertyValue, CultureInfo.InvariantCulture);
		}
		else if (string.Equals(strPropertyName, "StartRow", StringComparison.InvariantCultureIgnoreCase))
		{
			_startRow = Convert.ToInt32(strPropertyValue, CultureInfo.InvariantCulture);
		}
		else if (string.Equals(strPropertyName, "Ignore noise only clauses", StringComparison.InvariantCultureIgnoreCase))
		{
			_ignoreNoiseOnly = Convert.ToBoolean(strPropertyValue, CultureInfo.InvariantCulture);
		}
		else if (string.Equals(strPropertyName, "Command Time Out", StringComparison.InvariantCultureIgnoreCase))
		{
			_timeout = Convert.ToInt32(strPropertyValue, CultureInfo.InvariantCulture);
		}
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. Use the <see cref="M:Microsoft.Office.Server.Search.KeywordQuery.Execute" /> or <see cref="M:Microsoft.Office.Server.Search.FullTextSqlQuery.Execute" /> method instead. </summary>
	/// <returns>For more information about using the new Query object model, see Enterprise Search Query Object Model Overview.</returns>
	/// <param name="strQuery">This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</param>
	public DataSet Execute(string strQuery)
	{
		string strMachineNameOut;
		return Execute(strQuery, out strMachineNameOut);
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. Use the <see cref="M:Microsoft.Office.Server.Search.KeywordQuery.Execute" /> or <see cref="M:Microsoft.Office.Server.Search.FullTextSqlQuery.Execute" /> method instead.</summary>
	/// <param name="strQuery">This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</param>
	/// <param name="strMachineNameOut">This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</param>
	public DataSet Execute(string strQuery, out string strMachineNameOut)
	{
		strMachineNameOut = string.Empty;
		DataSet dataSet = new DataSet("Results");
		using ResultTable resultTable = DoExecute(strQuery);
		DataTable dataTable = new DataTable(resultTable.ResultType.ToString());
		dataTable.Load(resultTable);
		dataSet.Merge(dataTable);
		return dataSet;
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. The Enterprise Search in Microsoft Office SharePoint Server 2007 Query object model is implemented in the <see cref="N:Microsoft.Office.Server.Search.Query" /> namespace.</summary>
	/// <param name="strQuery">This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</param>
	/// <param name="cMaxHits">This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</param>
	/// <param name="cTotalDocs">This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</param>
	public void QueryStatistics(string strQuery, out uint cMaxHits, out uint cTotalDocs)
	{
		ResultTable resultTable = DoExecute(strQuery);
		cMaxHits = (uint)resultTable.TotalRows;
		cTotalDocs = uint.MaxValue;
	}

	internal ResultTable DoExecute(string strQuery)
	{
		using FullTextSqlQuery fullTextSqlQuery = new FullTextSqlQuery(_strAppName);
		fullTextSqlQuery.RowLimit = _maxRows;
		fullTextSqlQuery.StartRow = _startRow;
		fullTextSqlQuery.Timeout = _timeout;
		fullTextSqlQuery.IgnoreAllNoiseQuery = _ignoreNoiseOnly;
		fullTextSqlQuery.QueryText = strQuery;
		fullTextSqlQuery.ResultTypes = ResultType.RelevantResults;
		ResultTableCollection resultTableCollection = fullTextSqlQuery.Execute();
		return resultTableCollection[ResultType.RelevantResults];
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. The Enterprise Search Query object model is implemented in the <see cref="N:Microsoft.Office.Server.Search.Query" /> namespace.</summary>
	/// <returns>For more information about the new Query object model, see Enterprise Search Query Object Model Overview.</returns>
	/// <param name="strSiteName">This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</param>
	/// <param name="lCatListVersion">This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</param>
	public static string[] CatalogNames(string strSiteName, out long lCatListVersion)
	{
		lCatListVersion = -1L;
		return new string[1] { "portal_content" };
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. Use the <see cref="M:Microsoft.Office.Server.Search.Administration.Scopes.GetScopesForSite" /> method instead.</summary>
	/// <param name="strSiteName">This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</param>
	public static Array Scopes(string strSiteName)
	{
		return new object[0];
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. The Enterprise Search in Microsoft Office SharePoint Server 2007 Query object model is implemented in the <see cref="N:Microsoft.Office.Server.Search.Query" /> namespace.</summary>
	/// <param name="strSiteName">This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</param>
	public static void RebuildCatalogList(string strSiteName)
	{
	}
}
