using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Query;

/// <summary>Provides a means of reading query search results through the <see cref="T:System.Data.IDataReader" /> interface. Each row of the <see cref="T:System.Data.IDataReader" /> represents one search result.</summary>
[ClientCallableType(Name = "ResultTable", ServerTypeId = "{6780DF59-1036-4912-829B-432354F22656}", ValueObject = true, ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
[KnownType("GetExplicitKnownTypes")]
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class ResultTable : IDataReader, IDisposable, IDataRecord
{
	private DataTable _Table;

	private IDataReader _TableReader;

	private bool _TableReaderReady;

	private int _RowCount;

	private int _TotalRows;

	private bool _IsTotalRowsExact;

	private SPTimeZone _TimeZone;

	private int _TimeZoneID;

	private PropertyBag<ResultTable> _Properties;

	private Stopwatch _DeserializationStopwatch;

	[DataMember]
	[PropertyBagIgnored]
	public DataTable Table
	{
		get
		{
			return _Table;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("Table");
			}
			DisposeObject(_Table);
			_Table = value;
			ResetDataReader();
		}
	}

	[ClientCallable]
	[PropertyBagIgnored]
	public DataRowCollection ResultRows => _Table.Rows;

	[DataMember(Name = "Properties", Order = 2)]
	private IDictionary<string, object> WireProperties
	{
		get
		{
			return _Properties.GetDictionaryForSerialization();
		}
		set
		{
			_Properties = new PropertyBag<ResultTable>(this);
			foreach (KeyValuePair<string, object> item in value)
			{
				_Properties.InternalSet(item.Key, item.Value);
			}
		}
	}

	[PropertyBagIgnored]
	public IPropertyCollection Properties => _Properties;

	[ClientCallableProperty(Name = "Properties")]
	[PropertyBagIgnored]
	public Dictionary<string, object> Properties_Client => _Properties.InternalStorage;

	[PropertyBagDataMember]
	public int Order { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	[PropertyBagDataMember]
	public string ResultTitle { get; set; }

	[ClientCallableProperty(SetProperty = false)]
	[PropertyBagDataMember]
	public string ResultTitleUrl { get; set; }

	[ClientCallableProperty(SetProperty = false)]
	[PropertyBagDataMember]
	public string GroupTemplateId { get; set; }

	[ClientCallableProperty(SetProperty = false)]
	[PropertyBagDataMember]
	public string ItemTemplateId { get; set; }

	[PropertyBagDataMember]
	public Guid QueryRuleId { get; set; }

	[ClientCallableProperty(Name = "QueryRuleId")]
	[PropertyBagIgnored]
	public string QueryRuleId_Client => QueryRuleId.ToString();

	[PropertyBagDataMember]
	public Exception Error { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	[PropertyBagDataMember]
	public string TableType { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	[PropertyBagDataMember]
	public string QueryId { get; internal set; }

	[DataMember]
	[Obsolete("Use TableType instead.")]
	public ResultType ResultType
	{
		get
		{
			if (!Enum.TryParse<ResultType>(TableType, ignoreCase: false, out var result))
			{
				return ResultType.Extended;
			}
			return result;
		}
		private set
		{
		}
	}

	/// <summary>Gets the number of query results contained in the <see cref="T:Microsoft.SharePoint.Search.Query.ResultTable" /> object.</summary>
	/// <returns>The number of query results contained in the <see cref="T:Microsoft.SharePoint.Search.Query.ResultTable" /> object.</returns>
	[ClientCallableProperty(SetProperty = false)]
	[DataMember]
	public int RowCount
	{
		get
		{
			return _RowCount;
		}
		set
		{
			_RowCount = value;
		}
	}

	[ClientCallableProperty(SetProperty = false)]
	[DataMember]
	public int TotalRows
	{
		get
		{
			return _TotalRows;
		}
		set
		{
			_TotalRows = value;
		}
	}

	[ClientCallableProperty(SetProperty = false)]
	[DataMember]
	public int TotalRowsIncludingDuplicates { get; set; }

	[DataMember]
	public bool IsTotalRowsExact
	{
		get
		{
			return _IsTotalRowsExact;
		}
		internal set
		{
			_IsTotalRowsExact = value;
		}
	}

	[DataMember]
	internal int TimeZoneID
	{
		get
		{
			return _TimeZoneID;
		}
		set
		{
			_TimeZoneID = value;
			_TimeZone = null;
		}
	}

	private SPTimeZone TimeZone
	{
		get
		{
			if (_TimeZone == null)
			{
				_TimeZone = TimeZoneManager.LookupTimeZone(_TimeZoneID);
			}
			return _TimeZone;
		}
	}

	public int Depth => 0;

	/// <summary>Gets a Boolean value indicating if the ResultTable is closed.</summary>
	/// <returns>true if the ResultTable is closed; otherwise, false.</returns>
	public bool IsClosed => _TableReader.IsClosed;

	public int RecordsAffected => _TableReader.RecordsAffected;

	/// <summary>Gets the number of columns returned in the search results.</summary>
	/// <returns>A 32-bit integer representing the number of fields.</returns>
	public int FieldCount => _TableReader.FieldCount;

	/// <summary>Gets a search result from the collection, based on the name of the row to return.</summary>
	/// <param name="name">A string containing the name of the individual result row to return.</param>
	public object this[string name] => _TableReader[name];

	/// <summary>Gets a search result from the collection, based on the specified index.</summary>
	/// <param name="i">A 32-bit integer specifying the row index. </param>
	public object this[int i]
	{
		get
		{
			if (IsDBNull(i))
			{
				return null;
			}
			return _TableReader[i];
		}
	}

	public ResultTable()
	{
		_Properties = new PropertyBag<ResultTable>(this);
	}

	[Obsolete]
	public ResultTable(ResultTableInternal resultTableInternal, int timeZoneID)
	{
		if (resultTableInternal == null)
		{
			throw new ArgumentNullException("resultTableInternal");
		}
		DataTable dataTable = new DataTable(resultTableInternal.ResultType.ToString());
		dataTable.Load(resultTableInternal);
		Table = dataTable;
		TableType = resultTableInternal.ResultType.ToString();
		_RowCount = resultTableInternal.RowCount;
		_TotalRows = resultTableInternal.TotalRows;
		_IsTotalRowsExact = resultTableInternal.IsTotalRowsExact;
		_TimeZoneID = timeZoneID;
		_TimeZone = null;
		_Properties = new PropertyBag<ResultTable>(this);
		DisposeObject(resultTableInternal);
	}

	public ResultTable(DataTable resultTable, string tableType, int rowCount, int totalRows, bool isTotalRowsExact, int timeZoneID)
	{
		Init(resultTable, tableType, rowCount, totalRows, isTotalRowsExact, timeZoneID);
	}

	[Obsolete("Use a construtor that receives a string TableType rather than a ResultType")]
	public ResultTable(DataTable resultTable, ResultType resultType, int rowCount, int totalRows, bool isTotalRowsExact, int timeZoneID)
	{
		Init(resultTable, resultType.ToString(), rowCount, totalRows, isTotalRowsExact, timeZoneID);
	}

	private void Init(DataTable resultTable, string tableType, int rowCount, int totalRows, bool isTotalRowsExact, int timeZoneID)
	{
		if (resultTable == null)
		{
			throw new ArgumentNullException("resultTable");
		}
		Table = resultTable;
		TableType = tableType;
		_RowCount = rowCount;
		_TotalRows = totalRows;
		_IsTotalRowsExact = isTotalRowsExact;
		_TimeZoneID = timeZoneID;
		_TimeZone = null;
		_Properties = new PropertyBag<ResultTable>(this);
	}

	private void ResetDataReader()
	{
		DisposeObject(_TableReader);
		_TableReader = _Table.CreateDataReader();
		_TableReaderReady = true;
	}

	private void DisposeObject(IDisposable disposableObject)
	{
		if (disposableObject != null)
		{
			disposableObject.Dispose();
			disposableObject = null;
		}
	}

	private static List<Type> GetExplicitKnownTypes()
	{
		return PropertyBag.GetExplicitKnownTypes();
	}

	internal void CopyPropertiesTo(ResultTable destination, ICollection<string> skipProperties)
	{
		foreach (KeyValuePair<string, object> property in Properties)
		{
			if (!string.IsNullOrEmpty(property.Key) && (skipProperties == null || !skipProperties.Contains(property.Key)) && !destination._Properties.IsReadOnlyProperty(property.Key))
			{
				destination._Properties.InternalSet(property.Key, property.Value);
			}
		}
	}

	internal void RemoveColumn(string columnName)
	{
		if (_Table != null && _Table.Columns != null)
		{
			_Table.Columns.Remove(columnName);
			ResetDataReader();
		}
	}

	internal void AddColumn(string columnName)
	{
		if (_Table == null || _Table.Columns == null)
		{
			throw new InvalidOperationException();
		}
		_Table.Columns.Add(columnName);
		ResetDataReader();
	}

	internal void AddColumn(DataColumn column)
	{
		if (_Table == null || _Table.Columns == null)
		{
			throw new InvalidOperationException();
		}
		_Table.Columns.Add(column);
		ResetDataReader();
	}

	internal void RenameColumn(string oldName, string newName)
	{
		if (string.IsNullOrWhiteSpace(oldName))
		{
			throw new ArgumentOutOfRangeException("oldName");
		}
		if (string.IsNullOrWhiteSpace(newName))
		{
			throw new ArgumentOutOfRangeException("newName");
		}
		_Table.Columns[oldName].ColumnName = newName;
		ResetDataReader();
	}

	internal bool ContainsColumn(string columnName)
	{
		if (_Table == null || _Table.Columns == null)
		{
			return false;
		}
		return _Table.Columns.Contains(columnName);
	}

	public void Close()
	{
		Dispose();
	}

	public DataTable GetSchemaTable()
	{
		return _TableReader.GetSchemaTable();
	}

	public bool NextResult()
	{
		return false;
	}

	/// <summary>Advances the <see cref="T:System.Data.IDataReader" /> to the next record.</summary>
	/// <returns>true if there are more rows; otherwise, false.</returns>
	public bool Read()
	{
		if (!_TableReaderReady)
		{
			ResetDataReader();
		}
		_TableReaderReady = _TableReader.Read();
		return _TableReaderReady;
	}

	public void Dispose()
	{
		DisposeObject(_Table);
		DisposeObject(_TableReader);
	}

	/// <param name="i"></param>
	public bool GetBoolean(int i)
	{
		if (IsDBNull(i))
		{
			return false;
		}
		return _TableReader.GetBoolean(i);
	}

	/// <param name="i"></param>
	public byte GetByte(int i)
	{
		if (IsDBNull(i))
		{
			return 0;
		}
		return _TableReader.GetByte(i);
	}

	/// <param name="i"></param>
	/// <param name="fieldOffset"></param>
	/// <param name="buffer"></param>
	/// <param name="bufferoffset"></param>
	/// <param name="length"></param>
	public long GetBytes(int i, long fieldOffset, byte[] buffer, int bufferoffset, int length)
	{
		return _TableReader.GetBytes(i, fieldOffset, buffer, bufferoffset, length);
	}

	/// <param name="i"></param>
	public char GetChar(int i)
	{
		if (IsDBNull(i))
		{
			return '\0';
		}
		return _TableReader.GetChar(i);
	}

	/// <param name="i"></param>
	/// <param name="fieldoffset"></param>
	/// <param name="buffer"></param>
	/// <param name="bufferoffset"></param>
	/// <param name="length"></param>
	public long GetChars(int i, long fieldoffset, char[] buffer, int bufferoffset, int length)
	{
		return _TableReader.GetChars(i, fieldoffset, buffer, bufferoffset, length);
	}

	/// <param name="i"></param>
	public IDataReader GetData(int i)
	{
		throw new NotSupportedException();
	}

	/// <param name="i"></param>
	public string GetDataTypeName(int i)
	{
		return _TableReader.GetDataTypeName(i);
	}

	/// <param name="i"></param>
	public DateTime GetDateTime(int i)
	{
		if (IsDBNull(i))
		{
			return DateTime.MinValue;
		}
		DateTime dateTime = _TableReader.GetDateTime(i);
		if (TimeZone != null)
		{
			return TimeZone.UTCToLocalTime(dateTime);
		}
		return System.TimeZone.CurrentTimeZone.ToLocalTime(dateTime);
	}

	public DateTime GetDateTimeUtc(int i)
	{
		if (IsDBNull(i))
		{
			return DateTime.MinValue;
		}
		return _TableReader.GetDateTime(i);
	}

	/// <param name="i"></param>
	public decimal GetDecimal(int i)
	{
		if (IsDBNull(i))
		{
			return 0m;
		}
		return _TableReader.GetDecimal(i);
	}

	/// <param name="i"></param>
	public double GetDouble(int i)
	{
		if (IsDBNull(i))
		{
			return 0.0;
		}
		return _TableReader.GetDouble(i);
	}

	/// <param name="i"></param>
	public Type GetFieldType(int i)
	{
		return _TableReader.GetFieldType(i);
	}

	/// <param name="i"></param>
	public float GetFloat(int i)
	{
		if (IsDBNull(i))
		{
			return 0f;
		}
		return _TableReader.GetFloat(i);
	}

	/// <param name="i"></param>
	public Guid GetGuid(int i)
	{
		return _TableReader.GetGuid(i);
	}

	/// <param name="i"></param>
	public short GetInt16(int i)
	{
		if (IsDBNull(i))
		{
			return 0;
		}
		return _TableReader.GetInt16(i);
	}

	/// <param name="i"></param>
	public int GetInt32(int i)
	{
		if (IsDBNull(i))
		{
			return 0;
		}
		return _TableReader.GetInt32(i);
	}

	/// <param name="i"></param>
	public long GetInt64(int i)
	{
		if (IsDBNull(i))
		{
			return 0L;
		}
		return _TableReader.GetInt64(i);
	}

	/// <param name="i"></param>
	public string GetName(int i)
	{
		return _TableReader.GetName(i);
	}

	/// <param name="name"></param>
	public int GetOrdinal(string name)
	{
		return _TableReader.GetOrdinal(name);
	}

	/// <summary>Gets the string value of the field at the specified ordinal index.</summary>
	/// <returns>The string value of the specified field.</returns>
	/// <param name="i">The ordinal index of the string value to get.</param>
	public string GetString(int i)
	{
		if (IsDBNull(i))
		{
			return null;
		}
		return _TableReader.GetString(i);
	}

	/// <param name="i"></param>
	public object GetValue(int i)
	{
		return _TableReader.GetValue(i);
	}

	/// <param name="values"></param>
	public int GetValues(object[] values)
	{
		return _TableReader.GetValues(values);
	}

	/// <param name="i"></param>
	public bool IsDBNull(int i)
	{
		return _TableReader.IsDBNull(i);
	}

	[OnDeserializing]
	private void OnDeserializingMethod(StreamingContext context)
	{
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose))
		{
			_DeserializationStopwatch = Stopwatch.StartNew();
		}
	}

	[OnDeserialized]
	private void OnDeserializedMethod(StreamingContext context)
	{
		if (_DeserializationStopwatch != null)
		{
			_DeserializationStopwatch.Stop();
			ULS.SendTraceTag(1664269u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "ResultTable deserialization for QueryId {0} TableType {1} took {2} ms", QueryId, TableType, _DeserializationStopwatch.ElapsedMilliseconds);
			_DeserializationStopwatch = null;
		}
	}
}
