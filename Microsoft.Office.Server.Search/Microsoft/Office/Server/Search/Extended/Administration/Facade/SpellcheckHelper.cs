using System;
using System.Collections;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Linguistics;

namespace Microsoft.Office.Server.Search.Extended.Administration.Facade;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
internal sealed class SpellcheckHelper : Microsoft.Office.Server.Search.Extended.Administration.Facade.CentralAdminOMHelperBase
{
	private int _totalRecords;

	private SpellChecker _spellChecker;

	private Language _defaultLanguage;

	internal string DATA_COLUMN1_NAME = "name";

	internal string DATA_COLUMN2_NAME = "nameEncoded";

	internal string DATA_COLUMN3_NAME = "nameHtmlEncoded";

	internal bool IsSpellCheckerContextValid => _spellCheckerContext != null;

	internal bool IsSpellCheckerValid => GetSpellChecker(_defaultLanguage) != null;

	internal string SpellCheckerLanguage
	{
		get
		{
			if (_spellChecker == null)
			{
				return "";
			}
			return _spellChecker.Language.ToString();
		}
	}

	internal int TotalRecords => _totalRecords;

	internal SpellcheckHelper(Guid appid)
		: base(appid)
	{
		GetSpellCheckerContext();
		_defaultLanguage = Language.ANY;
		_spellChecker = GetSpellChecker(_defaultLanguage);
	}

	internal DataTable GetSpellCheckingExceptionsDataTable(Language language)
	{
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		dataTable.Columns.Add(new DataColumn(DATA_COLUMN1_NAME, Type.GetType("System.String")));
		_spellChecker = GetSpellChecker(language);
		if (_spellChecker != null)
		{
			foreach (string exclusion in _spellChecker.Exclusions)
			{
				DataRow dataRow = dataTable.NewRow();
				dataRow[DATA_COLUMN1_NAME] = exclusion;
				dataTable.Rows.Add(dataRow);
			}
		}
		return dataTable;
	}

	internal DataTable GetSpellCheckingExceptionsDataTable()
	{
		return GetSpellCheckingExceptionsDataTable(Language.ANY);
	}

	internal ArrayList GetSpellCheckingExceptions(string searchValue, int offset, int pageSize, string sortExpression, string sortDirection)
	{
		DataTable spellCheckingExceptionsDataTable = GetSpellCheckingExceptionsDataTable(Language.ANY);
		ArrayList arrayList = new ArrayList();
		string text = "";
		string filterExpression = DATA_COLUMN1_NAME + " LIKE '%" + searchValue + "%'";
		if (string.IsNullOrEmpty(searchValue))
		{
			filterExpression = DATA_COLUMN1_NAME + " LIKE '%'";
		}
		DataRow[] array = spellCheckingExceptionsDataTable.Select(filterExpression, sortExpression + " " + sortDirection.ToUpper(CultureInfo.InvariantCulture));
		int num = 0;
		DataRow[] array2 = array;
		foreach (DataRow dataRow in array2)
		{
			text = dataRow[DATA_COLUMN1_NAME].ToString();
			if (string.IsNullOrEmpty(searchValue) || text.Contains(searchValue))
			{
				num++;
				if (num > offset && arrayList.Count < pageSize)
				{
					arrayList.Add(text);
				}
			}
		}
		_totalRecords = num;
		return arrayList;
	}

	internal bool AddSpellcheckingException(string exceptionPhrase, Language language)
	{
		bool result = false;
		_spellChecker = GetSpellChecker(language);
		if (_spellChecker != null)
		{
			string[] array = exceptionPhrase.Split(';');
			for (int i = 0; i < array.Length; i++)
			{
				_spellChecker.Exclusions.Add(array[i].ToString());
				ULS.SendTraceTag(1684813938u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "AddSpellCheck.AddSpellcheckingException - Adding spell check exception: " + array[i].ToString());
			}
			result = true;
		}
		return result;
	}

	internal bool AddSpellcheckingException(string exceptionPhrase)
	{
		return AddSpellcheckingException(exceptionPhrase, Language.ANY);
	}

	internal bool ModifySpellcheckingException(string exceptionPhrase, string newExceptionPhrase)
	{
		RemoveSpellcheckingException(exceptionPhrase);
		return AddSpellcheckingException(newExceptionPhrase);
	}

	internal bool RemoveSpellcheckingException(string exceptionPhrase)
	{
		bool result = true;
		string[] array = exceptionPhrase.Split(';');
		for (int i = 0; i < array.Length; i++)
		{
			if (!_spellChecker.Exclusions.Remove(array[i].ToString()))
			{
				ULS.SendTraceTag(1684813939u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Removal failed for spell check exception: " + array[i].ToString());
				result = false;
			}
			else
			{
				ULS.SendTraceTag(1684813940u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Removed spell check exception: " + array[i].ToString());
			}
		}
		return result;
	}

	internal bool ExceptionExists(string excpetionPhrase)
	{
		bool result = false;
		DataTable spellCheckingExceptionsDataTable = GetSpellCheckingExceptionsDataTable();
		for (int i = 0; i < spellCheckingExceptionsDataTable.Rows.Count; i++)
		{
			if (excpetionPhrase.Equals(spellCheckingExceptionsDataTable.Rows[i][0].ToString()))
			{
				result = true;
				break;
			}
		}
		return result;
	}

	internal bool ClearSpellcheckingExceptions()
	{
		bool result = true;
		try
		{
			_spellChecker.Exclusions.Clear();
			if (_spellChecker.Exclusions.Count.Equals(0))
			{
				ULS.SendTraceTag(1684813941u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Removed all spell check exception successfully.");
			}
			else
			{
				ULS.SendTraceTag(1684813942u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "clear all spellcheck exceptions failed.");
				result = false;
			}
		}
		catch (Exception ex)
		{
			if (ex is AdminException)
			{
				throw;
			}
			ULS.SendTraceTag(1684813943u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "clear all spellcheck exceptions failed." + ex.Message);
			throw;
		}
		return result;
	}

	private SpellChecker GetSpellChecker(Language language)
	{
		SpellChecker result = null;
		foreach (SpellChecker spellChecker in _spellCheckerContext.SpellCheckers)
		{
			if (spellChecker.Language.Equals(language))
			{
				result = spellChecker;
				break;
			}
		}
		return result;
	}
}
