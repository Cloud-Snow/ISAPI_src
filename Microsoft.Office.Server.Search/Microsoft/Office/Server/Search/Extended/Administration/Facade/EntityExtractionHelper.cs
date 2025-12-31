using System;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Linguistics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Extended.Administration.Facade;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
internal sealed class EntityExtractionHelper : Microsoft.Office.Server.Search.Extended.Administration.Facade.CentralAdminOMHelperBase
{
	private int _totalRecords;

	internal string DATA_COLUMN1_NAME = "COLUMN1";

	internal string DATA_COLUMN2_NAME = "COLUMN2";

	internal string DATA_COLUMN3_NAME = "COLUMN3";

	internal string DATA_COLUMN4_NAME = "COLUMN4";

	internal bool IsEntityExtracctorConextValid => _entityExtractorContext != null;

	internal int TotalRecords => _totalRecords;

	internal EntityExtractionHelper(Guid appId)
		: base(appId)
	{
		_entityExtractorContext = GetEntityExtracorContext();
	}

	internal DataTable GetExtractorDataTable(Language language)
	{
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		dataTable.Columns.Add(new DataColumn(DATA_COLUMN1_NAME, Type.GetType("System.String")));
		dataTable.Columns.Add(new DataColumn(DATA_COLUMN2_NAME, Type.GetType("System.String")));
		dataTable.Columns.Add(new DataColumn(DATA_COLUMN3_NAME, Type.GetType("System.String")));
		dataTable.Columns.Add(new DataColumn(DATA_COLUMN4_NAME, Type.GetType("System.String")));
		try
		{
			foreach (TermEntityExtractor termEntityExtractor in _entityExtractorContext.TermEntityExtractors)
			{
				if (termEntityExtractor.Language.Equals(language))
				{
					DataRow dataRow = dataTable.NewRow();
					dataRow[DATA_COLUMN1_NAME] = termEntityExtractor.Name;
					dataRow[DATA_COLUMN2_NAME] = SPHttpUtility.UrlKeyValueEncode(termEntityExtractor.Name);
					dataRow[DATA_COLUMN3_NAME] = termEntityExtractor.Inclusions.Count.ToString(CultureInfo.InvariantCulture);
					dataRow[DATA_COLUMN4_NAME] = termEntityExtractor.Exclusions.Count.ToString(CultureInfo.InvariantCulture);
					dataTable.Rows.Add(dataRow);
				}
			}
			return dataTable;
		}
		catch (Exception ex)
		{
			if (ex is AdminException)
			{
				throw;
			}
			ULS.SendExceptionTag(1684813683u, ULSCat.msoulscat_SEARCH_Admin, ex, "No TermEntityExtractors found, exception thrown");
			throw;
		}
	}

	internal DataTable GetExtractorDataTable()
	{
		return GetExtractorDataTable(Language.ANY);
	}

	private DataTable GetFilteredTable(DataTable dt, string searchValue, int offset, int pageSize, string sortExpression, string sortDirection)
	{
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		dataTable = dt.Clone();
		int num = 0;
		string text = "";
		string filterExpression = DATA_COLUMN1_NAME + " LIKE '%" + searchValue + "%'";
		if (string.IsNullOrEmpty(searchValue))
		{
			filterExpression = DATA_COLUMN1_NAME + " LIKE '%'";
		}
		DataRow[] array = dt.Select(filterExpression, sortExpression + " " + sortDirection.ToUpper(CultureInfo.InvariantCulture));
		DataRow[] array2 = array;
		foreach (DataRow dataRow in array2)
		{
			text = dataRow[DATA_COLUMN1_NAME].ToString();
			if (string.IsNullOrEmpty(searchValue) || text.Contains(searchValue))
			{
				if (num >= offset && dataTable.Rows.Count < pageSize)
				{
					dataTable.ImportRow(dataRow);
				}
				num++;
			}
		}
		_totalRecords = num;
		return dataTable;
	}

	internal DataTable GetExtractorTable(string searchValue, int offset, int pageSize, string sortExpression, string sortDirection)
	{
		DataTable extractorDataTable = GetExtractorDataTable(Language.ANY);
		return GetFilteredTable(extractorDataTable, searchValue, offset, pageSize, sortExpression, sortDirection);
	}

	internal DataTable GetExtractorExcludeList(string extractorName, string searchValue, int offset, int pageSize, string sortExpression, string sortDirection)
	{
		DataTable extractorExcludeDataTable = GetExtractorExcludeDataTable(extractorName, Language.ANY);
		return GetFilteredTable(extractorExcludeDataTable, searchValue, offset, pageSize, sortExpression, sortDirection);
	}

	internal DataTable GetExtractorIncludeList(string extractorName, string searchValue, int offset, int pageSize, string sortExpression, string sortDirection)
	{
		DataTable extractorIncludeDataTable = GetExtractorIncludeDataTable(extractorName, Language.ANY);
		return GetFilteredTable(extractorIncludeDataTable, searchValue, offset, pageSize, sortExpression, sortDirection);
	}

	private DataTable GetExtractorExcludeDataTable(string extractorName, Language language)
	{
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		dataTable.Columns.Add(new DataColumn(DATA_COLUMN1_NAME, Type.GetType("System.String")));
		dataTable.Columns.Add(new DataColumn(DATA_COLUMN2_NAME, Type.GetType("System.String")));
		dataTable.Columns.Add(new DataColumn(DATA_COLUMN3_NAME, Type.GetType("System.String")));
		TermEntityExtractor extractor = GetExtractor(extractorName, language);
		if (extractor != null)
		{
			foreach (string exclusion in extractor.Exclusions)
			{
				DataRow dataRow = dataTable.NewRow();
				dataRow[DATA_COLUMN1_NAME] = exclusion;
				dataRow[DATA_COLUMN2_NAME] = SPHttpUtility.UrlKeyValueEncode(extractorName);
				dataRow[DATA_COLUMN3_NAME] = SPHttpUtility.UrlKeyValueEncode(exclusion);
				dataTable.Rows.Add(dataRow);
			}
		}
		return dataTable;
	}

	internal DataTable GetExtractorExcludeDataTable(string extractorName)
	{
		return GetExtractorExcludeDataTable(extractorName, Language.ANY);
	}

	private DataTable GetExtractorIncludeDataTable(string extractorName, Language language)
	{
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		dataTable.Columns.Add(new DataColumn(DATA_COLUMN1_NAME, Type.GetType("System.String")));
		dataTable.Columns.Add(new DataColumn(DATA_COLUMN2_NAME, Type.GetType("System.String")));
		dataTable.Columns.Add(new DataColumn(DATA_COLUMN3_NAME, Type.GetType("System.String")));
		TermEntityExtractor extractor = GetExtractor(extractorName, language);
		if (extractor != null)
		{
			foreach (string inclusion in extractor.Inclusions)
			{
				DataRow dataRow = dataTable.NewRow();
				dataRow[DATA_COLUMN1_NAME] = inclusion;
				dataRow[DATA_COLUMN2_NAME] = SPHttpUtility.UrlKeyValueEncode(extractorName);
				dataRow[DATA_COLUMN3_NAME] = SPHttpUtility.UrlKeyValueEncode(inclusion);
				dataTable.Rows.Add(dataRow);
			}
		}
		return dataTable;
	}

	internal DataTable GetExtractorIncludeDataTable(string extractorName)
	{
		return GetExtractorIncludeDataTable(extractorName, Language.ANY);
	}

	internal bool IncludeEntityExists(string extractorName, string entity, Language language)
	{
		bool result = false;
		TermEntityExtractor extractor = GetExtractor(extractorName, language);
		foreach (string inclusion in extractor.Inclusions)
		{
			if (inclusion.Equals(entity))
			{
				result = true;
				break;
			}
		}
		return result;
	}

	internal bool ExcludeEntityExists(string extractorName, string entity, Language language)
	{
		bool result = false;
		TermEntityExtractor extractor = GetExtractor(extractorName, language);
		foreach (string exclusion in extractor.Exclusions)
		{
			if (exclusion.Equals(entity))
			{
				result = true;
				break;
			}
		}
		return result;
	}

	internal bool ExtractorExisits(string extractorName, Language language)
	{
		return GetExtractor(extractorName, language) != null;
	}

	internal void AddExcludeEntity(string extractorName, string entity, Language language)
	{
		TermEntityExtractor extractor = GetExtractor(extractorName, language);
		extractor.Exclusions.Add(entity);
	}

	internal void AddExcludeEntity(string extractorName, string entity)
	{
		AddExcludeEntity(extractorName, entity, Language.ANY);
	}

	internal bool RemoveExcludeEntity(string extractorName, string entity, Language language)
	{
		bool result = false;
		TermEntityExtractor extractor = GetExtractor(extractorName, language);
		if (extractor != null)
		{
			result = extractor.Exclusions.Remove(entity);
		}
		return result;
	}

	internal bool RemoveExcludeEntity(string extractorName, string entity)
	{
		return RemoveExcludeEntity(extractorName, entity, Language.ANY);
	}

	internal bool ModifyExcludeEntity(string extractorName, string entityName, string newEntityName, Language language)
	{
		TermEntityExtractor extractor = GetExtractor(extractorName, language);
		bool result = extractor.Exclusions.Remove(entityName);
		extractor.Exclusions.Add(newEntityName);
		return result;
	}

	internal void AddIncludeEntity(string extractorName, string entity, Language language)
	{
		GetExtractor(extractorName, language)?.Inclusions.Add(entity);
	}

	internal void AddIncludeEntity(string extractorName, string entity)
	{
		AddIncludeEntity(extractorName, entity, Language.ANY);
	}

	internal bool RemoveIncludeEntity(string extractorName, string entity, Language language)
	{
		bool result = false;
		TermEntityExtractor extractor = GetExtractor(extractorName, language);
		if (extractor != null)
		{
			result = extractor.Inclusions.Remove(entity);
		}
		return result;
	}

	internal bool RemoveIncludeEntity(string extractorName, string entity)
	{
		return RemoveIncludeEntity(extractorName, entity);
	}

	internal bool ModifyIncludeEntity(string extractorName, string entityName, string newEntityName, Language language)
	{
		bool flag = false;
		TermEntityExtractor extractor = GetExtractor(extractorName, language);
		flag = extractor.Inclusions.Remove(entityName);
		extractor.Inclusions.Add(newEntityName);
		return flag;
	}

	private TermEntityExtractor GetExtractor(string extractorName, Language language)
	{
		try
		{
			foreach (TermEntityExtractor termEntityExtractor in _entityExtractorContext.TermEntityExtractors)
			{
				if (termEntityExtractor.Name.Equals(extractorName) && termEntityExtractor.Language.Equals(language))
				{
					return termEntityExtractor;
				}
			}
		}
		catch (Exception ex)
		{
			if (ex is AdminException)
			{
				throw;
			}
			_lastError = ex.Message;
			ULS.SendExceptionTag(1684813684u, ULSCat.msoulscat_SEARCH_Admin, ex, "No TermEntityExtractor found, exception thrown");
			throw;
		}
		return null;
	}
}
