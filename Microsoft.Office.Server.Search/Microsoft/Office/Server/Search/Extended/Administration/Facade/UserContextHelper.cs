using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Text.RegularExpressions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Extended.Administration.Common;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Extended.Administration.Facade;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
internal sealed class UserContextHelper : Microsoft.Office.Server.Search.Extended.Administration.Facade.AdminOMHelperBase
{
	private DataTable _userContextListTable;

	private int _totalRecords;

	private DataTable _userPropertyTable;

	internal DataTable UserContextListTable => _userContextListTable;

	internal DataTable UserPropertyTable
	{
		get
		{
			return _userPropertyTable;
		}
		set
		{
			_userPropertyTable = value;
			CreateUserContextListSchema();
		}
	}

	internal int TotalRecords => _totalRecords;

	internal UserContextHelper()
	{
		_userContextListTable = new DataTable();
		_userContextListTable.Locale = CultureInfo.InvariantCulture;
	}

	internal UserContextHelper(string siteID)
		: base(siteID)
	{
		try
		{
			_userContextListTable = new DataTable();
			_userContextListTable.Locale = CultureInfo.InvariantCulture;
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1684813946u, ULSCat.msoulscat_SEARCH_Admin, ex);
			throw;
		}
	}

	internal UserContextHelper(string SiteID, SPServiceContext ServiceContext)
		: base(SiteID, ServiceContext)
	{
		_userContextListTable = new DataTable();
		_userContextListTable.Locale = CultureInfo.InvariantCulture;
	}

	internal DataTable GetContextNames(string searchValue, int offset, int pageSize, string sortExpression)
	{
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		dataTable.Columns.Add(new DataColumn(Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USER_CONTEXT_DISPLAY_NAME_COLUMN));
		dataTable.Columns.Add(new DataColumn(Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USER_CONTEXT_DISPLAY_NAME_URL_COLUMN));
		ContextSortField sortField = ContextSortField.Name;
		Microsoft.Office.Server.Search.Extended.Administration.Common.SortDirection sortDirection = Microsoft.Office.Server.Search.Extended.Administration.Common.SortDirection.Ascending;
		SortDirection sortDirection2 = SortDirection.Ascending;
		if (sortDirection == Microsoft.Office.Server.Search.Extended.Administration.Common.SortDirection.Descending)
		{
			sortDirection2 = SortDirection.Descending;
		}
		if (!string.IsNullOrEmpty(sortExpression) && string.Compare(sortExpression, Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USER_CONTEXT_DISPLAY_NAME, StringComparison.OrdinalIgnoreCase) == 0)
		{
			sortField = ContextSortField.Name;
		}
		ContextCollection contextCollection = (string.IsNullOrEmpty(searchValue) ? _searchSettingsGroup.Contexts : _searchSettingsGroup.GetContexts(searchValue));
		_totalRecords = contextCollection.Count;
		IEnumerator<Context> enumerator = contextCollection.GetEnumerator(sortField, sortDirection2, offset, pageSize);
		ULS.SendTraceTag(1684814128u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, string.Format(CultureInfo.InvariantCulture, "Begin Fetching user list for {0}.", new object[1] { searchValue }));
		while (enumerator.MoveNext())
		{
			Context current = enumerator.Current;
			DataRow dataRow = dataTable.NewRow();
			dataRow[Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USER_CONTEXT_DISPLAY_NAME_COLUMN] = current.Name;
			dataRow[Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USER_CONTEXT_DISPLAY_NAME_URL_COLUMN] = SPHttpUtility.UrlKeyValueEncode(current.Name);
			dataTable.Rows.Add(dataRow);
		}
		ULS.SendTraceTag(1684814129u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, string.Format(CultureInfo.InvariantCulture, "End Fetching user list for {0}.", new object[1] { searchValue }));
		DataTable dataTable2 = new DataTable();
		dataTable2.Locale = CultureInfo.InvariantCulture;
		dataTable2.Columns.AddRange(new DataColumn[2]
		{
			new DataColumn("Text", typeof(string)),
			new DataColumn("Value", typeof(string))
		});
		ULS.SendTraceTag(1684814130u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, string.Format(CultureInfo.InvariantCulture, "Begin copying user context names to datatable"));
		foreach (DataRow row in dataTable.Rows)
		{
			DataRow dataRow3 = dataTable2.NewRow();
			object value = (dataRow3["Value"] = row[Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USER_CONTEXT_DISPLAY_NAME_COLUMN]);
			dataRow3["Text"] = value;
			dataTable2.Rows.Add(dataRow3);
			ULS.SendTraceTag(1684814131u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, string.Format(CultureInfo.InvariantCulture, "Copied user context name {0} ", new object[1] { row[Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USER_CONTEXT_DISPLAY_NAME_COLUMN] }));
		}
		ULS.SendTraceTag(1684814132u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, string.Format(CultureInfo.InvariantCulture, "End copying user context names to datatable"));
		return dataTable2;
	}

	internal Dictionary<string, string> GetUserContext(string ctxName)
	{
		_lastError = string.Empty;
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		if (string.IsNullOrEmpty(ctxName))
		{
			ULS.SendTraceTag(1684814133u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "User Context name is null or empty.");
			_lastError = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSADMIN_User_Context_Does_Not_Exist_Or_Deleted_Error), new object[1] { ctxName });
			_numericErrorCode = Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.INVALID_OR_DELETED_USER_CONTEXT_ERROR_CODE;
			return dictionary;
		}
		ContextCollection contexts = _searchSettingsGroup.Contexts;
		if (!contexts.ContainsContext(ctxName))
		{
			_lastError = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_UserContext_NoUserContext), new object[1] { ctxName });
			_numericErrorCode = Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.INVALID_OR_DELETED_USER_CONTEXT_ERROR_CODE;
			ULS.SendTraceTag(1684814134u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "Requested User Context {0} is not found.", new object[1] { ctxName }));
			return dictionary;
		}
		Context context = contexts[ctxName];
		dictionary[Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USER_CONTEXT_NAME] = context.Name;
		if (context.ContextExpression == null)
		{
			return dictionary;
		}
		try
		{
			IEnumerator<ContextExpression> enumerator = context.ContextExpression.GetEnumerator();
			while (enumerator.MoveNext())
			{
				ContextExpression current = enumerator.Current;
				if (current is KeyValueAtomicContextExpression keyValueAtomicContextExpression)
				{
					if (_userPropertyTable == null)
					{
						continue;
					}
					foreach (DataRow row in _userPropertyTable.Rows)
					{
						if (string.Compare(keyValueAtomicContextExpression.Key, row["Name"].ToString(), StringComparison.OrdinalIgnoreCase) == 0)
						{
							dictionary[row["Name"].ToString()] = keyValueAtomicContextExpression.Value;
							break;
						}
					}
				}
				else
				{
					if (!(current is AggregateContextExpression aggregateContextExpression) || current.Type != ExpressionTypes.OR)
					{
						continue;
					}
					foreach (ContextExpression item in aggregateContextExpression)
					{
						KeyValueAtomicContextExpression keyValueAtomicContextExpression2 = item as KeyValueAtomicContextExpression;
						foreach (DataRow row2 in _userPropertyTable.Rows)
						{
							if (string.Compare(keyValueAtomicContextExpression2.Key, row2["Name"].ToString(), StringComparison.OrdinalIgnoreCase) == 0)
							{
								if (dictionary.ContainsKey(row2["Name"].ToString()))
								{
									Dictionary<string, string> dictionary2;
									string key;
									(dictionary2 = dictionary)[key = row2["Name"].ToString()] = dictionary2[key] + ", " + keyValueAtomicContextExpression2.Value;
								}
								else
								{
									dictionary[row2["Name"].ToString()] = ", " + keyValueAtomicContextExpression2.Value;
								}
								dictionary[row2["Name"].ToString()] = dictionary[row2["Name"].ToString()].TrimStart(',').Trim();
								break;
							}
						}
					}
				}
			}
		}
		catch (NullReferenceException ex)
		{
			ULS.SendExceptionTag(1684814136u, ULSCat.msoulscat_SEARCH_Admin, ex, string.Format(CultureInfo.InvariantCulture, "Failed to parse user context expression for user context '{0}'", new object[1] { context.Name }));
			_lastError = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_UserContext_ContextExpression_Parse_Failure), new object[1] { context.Name });
		}
		ULS.SendTraceTag(1684814135u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, string.Format(CultureInfo.InvariantCulture, "Fetched user context data for {0}.", new object[1] { context.Name }));
		return dictionary;
	}

	internal bool SaveUserContext(Mode mode, Dictionary<string, string> userContextDict)
	{
		_lastError = string.Empty;
		_numericErrorCode = 0;
		bool result = true;
		string text = (string.IsNullOrEmpty(userContextDict[Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USER_CONTEXT_KEY]) ? userContextDict[Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USER_CONTEXT_NAME] : userContextDict[Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USER_CONTEXT_KEY]);
		string strA = (string.IsNullOrEmpty(userContextDict[Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USER_CONTEXT_KEY]) ? string.Empty : userContextDict[Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USER_CONTEXT_KEY]);
		string text2 = userContextDict[Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USER_CONTEXT_NAME];
		ContextCollection contexts = _searchSettingsGroup.Contexts;
		try
		{
			Context context;
			if (mode == Mode.Add)
			{
				if (contexts.ContainsContext(text))
				{
					_lastError = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSADMIN_Duplicate_User_Context_Error), new object[1] { text });
					_numericErrorCode = Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.DUP_USER_CONTEXT_ERROR_CODE;
					return false;
				}
				context = contexts.AddContext(text);
			}
			else
			{
				if (!contexts.ContainsContext(text))
				{
					_lastError = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSADMIN_User_Context_Does_Not_Exist_Or_Deleted_Error), new object[1] { text });
					_numericErrorCode = Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.INVALID_OR_DELETED_USER_CONTEXT_ERROR_CODE;
					return false;
				}
				if (string.Compare(strA, text2, StringComparison.OrdinalIgnoreCase) != 0 && contexts.ContainsContext(text2))
				{
					_lastError = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSADMIN_Duplicate_User_Context_Error), new object[1] { text2 });
					_numericErrorCode = Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.DUP_USER_CONTEXT_ERROR_CODE;
					return false;
				}
				context = contexts.GetContext(text);
				context.Name = userContextDict[Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USER_CONTEXT_NAME];
				if (context.ContextExpression != null)
				{
					context.ContextExpression.Clear();
				}
			}
			if (_userPropertyTable != null)
			{
				AggregateContextExpression aggregateContextExpression = context.AddAndExpression();
				foreach (DataRow row in _userPropertyTable.Rows)
				{
					string[] array = Regex.Split(userContextDict[row["Name"].ToString()], ",");
					bool flag = false;
					if (array.Length > 1)
					{
						string[] array2 = array;
						foreach (string value in array2)
						{
							if (!string.IsNullOrEmpty(value))
							{
								flag = true;
								break;
							}
						}
						if (!flag)
						{
							continue;
						}
						AggregateContextExpression aggregateContextExpression2 = aggregateContextExpression.AddOrExpression();
						string[] array3 = array;
						foreach (string text3 in array3)
						{
							if (!string.IsNullOrEmpty(text3.Trim()))
							{
								aggregateContextExpression2.AddMatchExpression(row["Name"].ToString(), text3.Trim());
							}
						}
					}
					else if (!string.IsNullOrEmpty(array[0].Trim()))
					{
						aggregateContextExpression.AddMatchExpression(row["Name"].ToString(), array[0].Trim());
					}
				}
			}
		}
		catch (Exception ex)
		{
			if (ex is AdminException)
			{
				throw;
			}
			ULS.SendExceptionTag(1702375539u, ULSCat.msoulscat_SEARCH_Admin, ex, "Failed to save user context " + text);
			_lastError = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSADMIN_Save_User_Context_Error);
			throw;
		}
		return result;
	}

	internal bool DeleteData(string userContextName)
	{
		bool result = false;
		try
		{
			ContextCollection contexts = _searchSettingsGroup.Contexts;
			if (!contexts.ContainsContext(userContextName))
			{
				_lastError = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSADMIN_User_Context_Does_Not_Exist_Or_Deleted_Error), new object[1] { userContextName });
				return result;
			}
			Context context = contexts[userContextName];
			if (context.SearchSettings.Count > 0)
			{
				foreach (SearchSetting searchSetting in context.SearchSettings)
				{
					searchSetting.DetachContext(context);
				}
			}
			contexts.RemoveContext(userContextName);
			return true;
		}
		catch (Exception ex)
		{
			if (ex is AdminException)
			{
				throw;
			}
			ULS.SendExceptionTag(1684814137u, ULSCat.msoulscat_SEARCH_Admin, ex, "Failed to delete user context " + userContextName);
			_lastError = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSADMIN_Delete_User_Context_Error);
			throw;
		}
	}

	internal DataTable GetContextList(string searchValue, int offset, int pageSize, string sortExpression, Microsoft.Office.Server.Search.Extended.Administration.Common.SortDirection sortDirection)
	{
		_lastError = string.Empty;
		DataTable dataTable = _userContextListTable.Clone();
		ContextSortField sortField = ContextSortField.Name;
		SortDirection sortDirection2 = SortDirection.Ascending;
		if (sortDirection == Microsoft.Office.Server.Search.Extended.Administration.Common.SortDirection.Descending)
		{
			sortDirection2 = SortDirection.Descending;
		}
		if (!string.IsNullOrEmpty(sortExpression) && string.Compare(sortExpression, Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USER_CONTEXT_DISPLAY_NAME, StringComparison.OrdinalIgnoreCase) == 0)
		{
			sortField = ContextSortField.Name;
		}
		ContextCollection contextCollection = (string.IsNullOrEmpty(searchValue) ? _searchSettingsGroup.Contexts : _searchSettingsGroup.GetContexts(searchValue));
		_totalRecords = contextCollection.Count;
		IEnumerator<Context> enumerator = contextCollection.GetEnumerator(sortField, sortDirection2, offset, pageSize);
		ULS.SendTraceTag(1684814177u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, string.Format(CultureInfo.InvariantCulture, "Begin Fetching user list for {0}.", new object[1] { searchValue }));
		while (enumerator.MoveNext())
		{
			Context current = enumerator.Current;
			DataRow dataRow = dataTable.NewRow();
			dataRow[Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USER_CONTEXT_DISPLAY_NAME_COLUMN] = current.Name;
			dataRow[Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USER_CONTEXT_DISPLAY_NAME_URL_COLUMN] = SPHttpUtility.UrlKeyValueEncode(current.Name);
			ULS.SendTraceTag(1684814178u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, string.Format(CultureInfo.InvariantCulture, "Fetched user context {0}.", new object[1] { current.Name }));
			if (current.ContextExpression == null)
			{
				continue;
			}
			IEnumerator<ContextExpression> enumerator2 = current.ContextExpression.GetEnumerator();
			ULS.SendTraceTag(1684814179u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, string.Format(CultureInfo.InvariantCulture, "Begin Fetching dynamic context properties for {0}.", new object[1] { searchValue }));
			try
			{
				while (enumerator2.MoveNext())
				{
					ContextExpression current2 = enumerator2.Current;
					if (current2 is KeyValueAtomicContextExpression keyValueAtomicContextExpression)
					{
						if (_userPropertyTable == null)
						{
							continue;
						}
						foreach (DataRow row in _userPropertyTable.Rows)
						{
							if (string.Compare(keyValueAtomicContextExpression.Key, row["Name"].ToString(), StringComparison.OrdinalIgnoreCase) == 0 && dataTable.Columns.Contains(row["Name"].ToString()))
							{
								dataRow[row["Name"].ToString()] = keyValueAtomicContextExpression.Value;
								ULS.SendTraceTag(1684814180u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, string.Format(CultureInfo.InvariantCulture, "Fetched user context expression {0}.", new object[1] { keyValueAtomicContextExpression.Value }));
								break;
							}
						}
					}
					else
					{
						if (!(current2 is AggregateContextExpression aggregateContextExpression) || current2.Type != ExpressionTypes.OR || _userPropertyTable == null)
						{
							continue;
						}
						foreach (ContextExpression item in aggregateContextExpression)
						{
							KeyValueAtomicContextExpression keyValueAtomicContextExpression2 = item as KeyValueAtomicContextExpression;
							foreach (DataRow row2 in _userPropertyTable.Rows)
							{
								if (string.Compare(keyValueAtomicContextExpression2.Key, row2["Name"].ToString(), StringComparison.OrdinalIgnoreCase) == 0 && dataTable.Columns.Contains(row2["Name"].ToString()))
								{
									if (dataRow[row2["Name"].ToString()] != null)
									{
										DataRow dataRow4;
										string columnName;
										(dataRow4 = dataRow)[columnName = row2["Name"].ToString()] = string.Concat(dataRow4[columnName], ", ", keyValueAtomicContextExpression2.Value);
									}
									else
									{
										dataRow[row2["Name"].ToString()] = ", " + keyValueAtomicContextExpression2.Value;
									}
									dataRow[row2["Name"].ToString()] = dataRow[row2["Name"].ToString()].ToString().TrimStart(',').Trim();
									break;
								}
							}
						}
					}
				}
			}
			catch (NullReferenceException ex)
			{
				ULS.SendExceptionTag(1702375540u, ULSCat.msoulscat_SEARCH_Admin, ex, string.Format(CultureInfo.InvariantCulture, "Failed to parse user context expression for user context '{0}'", new object[1] { current.Name }));
				_lastError = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_UserContext_ContextExpression_Parse_Failure), new object[1] { current.Name });
			}
			ULS.SendTraceTag(1684814181u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, string.Format(CultureInfo.InvariantCulture, "End Fetching dynamic context properties for {0}.", new object[1] { searchValue }));
			dataTable.Rows.Add(dataRow);
		}
		ULS.SendTraceTag(1684814182u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, string.Format(CultureInfo.InvariantCulture, "End Fetching user list for {0}.", new object[1] { searchValue }));
		return dataTable;
	}

	private void CreateUserContextListSchema()
	{
		_userContextListTable.Columns.Add(Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USER_CONTEXT_DISPLAY_NAME_COLUMN, typeof(string));
		_userContextListTable.Columns.Add(Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USER_CONTEXT_DISPLAY_NAME_URL_COLUMN, typeof(string));
		if (_userPropertyTable == null)
		{
			return;
		}
		foreach (DataRow row in _userPropertyTable.Rows)
		{
			_userContextListTable.Columns.Add(row["Name"].ToString(), typeof(string));
		}
	}
}
