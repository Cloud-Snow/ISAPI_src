using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Data;
using System.Globalization;
using System.Text;
using System.Xml;
using Microsoft.Data.Edm;
using Microsoft.Data.OData;
using Microsoft.SharePoint.Client.Rest;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Client;

public static class ODataConvert
{
	private static Dictionary<Type, Func<object, string>> s_primitiveToStringFunc;

	private static string FuncBoolToString(object value)
	{
		if (!(bool)value)
		{
			return "false";
		}
		return "true";
	}

	private static string FuncByteToString(object value)
	{
		return ((byte)value).ToString(CultureInfo.InvariantCulture);
	}

	private static string FuncSByteToString(object value)
	{
		return ((sbyte)value).ToString(CultureInfo.InvariantCulture);
	}

	private static string FuncInt16ToString(object value)
	{
		return ((short)value).ToString(CultureInfo.InvariantCulture);
	}

	private static string FuncUInt16ToString(object value)
	{
		return ((ushort)value).ToString(CultureInfo.InvariantCulture);
	}

	private static string FuncInt32ToString(object value)
	{
		return ((int)value).ToString(CultureInfo.InvariantCulture);
	}

	private static string FuncUInt32ToString(object value)
	{
		return ((uint)value).ToString(CultureInfo.InvariantCulture);
	}

	private static string FuncInt64ToString(object value)
	{
		return ((long)value).ToString(CultureInfo.InvariantCulture);
	}

	private static string FuncUInt64ToString(object value)
	{
		return ((ulong)value).ToString(CultureInfo.InvariantCulture);
	}

	private static string FuncSingleToString(object value)
	{
		return ((float)value).ToString(CultureInfo.InvariantCulture);
	}

	private static string FuncDoubleToString(object value)
	{
		return ((double)value).ToString(CultureInfo.InvariantCulture);
	}

	private static string FuncDecimalToString(object value)
	{
		return ((decimal)value).ToString(CultureInfo.InvariantCulture);
	}

	private static string FuncDateTimeToString(object value)
	{
		return ((DateTime)value).ToString("o", CultureInfo.InvariantCulture);
	}

	private static string FuncDateTimeOffsetToString(object value)
	{
		return ((DateTimeOffset)value).ToString("o", CultureInfo.InvariantCulture);
	}

	private static string FuncTimeSpanToString(object value)
	{
		return XmlConvert.ToString((TimeSpan)value);
	}

	private static string FuncGuidToString(object value)
	{
		return ((Guid)value).ToString("D");
	}

	private static string FuncByteArrayToString(object value)
	{
		StringBuilder stringBuilder = new StringBuilder();
		byte[] array = (byte[])value;
		for (int i = 0; i < array.Length; i++)
		{
			stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "{0:X}", new object[1] { (int)array[i] });
		}
		return stringBuilder.ToString();
	}

	private static string FuncStringToString(object value)
	{
		return (string)value;
	}

	internal static string GetPrimitiveStringValue(object value)
	{
		if (value == null || value == DBNull.Value)
		{
			return "null";
		}
		Dictionary<Type, Func<object, string>> dictionary = s_primitiveToStringFunc;
		if (dictionary == null)
		{
			dictionary = new Dictionary<Type, Func<object, string>>();
			dictionary[typeof(bool)] = FuncBoolToString;
			dictionary[typeof(byte)] = FuncByteToString;
			dictionary[typeof(sbyte)] = FuncSByteToString;
			dictionary[typeof(short)] = FuncInt16ToString;
			dictionary[typeof(ushort)] = FuncUInt16ToString;
			dictionary[typeof(int)] = FuncInt32ToString;
			dictionary[typeof(uint)] = FuncUInt32ToString;
			dictionary[typeof(long)] = FuncInt64ToString;
			dictionary[typeof(ulong)] = FuncUInt64ToString;
			dictionary[typeof(float)] = FuncSingleToString;
			dictionary[typeof(double)] = FuncDoubleToString;
			dictionary[typeof(decimal)] = FuncDecimalToString;
			dictionary[typeof(DateTime)] = FuncDateTimeToString;
			dictionary[typeof(DateTimeOffset)] = FuncDateTimeOffsetToString;
			dictionary[typeof(TimeSpan)] = FuncTimeSpanToString;
			dictionary[typeof(Guid)] = FuncGuidToString;
			dictionary[typeof(string)] = FuncStringToString;
			dictionary[typeof(byte[])] = FuncByteArrayToString;
			s_primitiveToStringFunc = dictionary;
		}
		Type type = value.GetType();
		if (dictionary.TryGetValue(type, out var value2))
		{
			return value2(value);
		}
		throw new ClientServiceException(Resources.GetString("CannotSerializeData", type.FullName));
	}

	public static object ToODataValue(Enum value, ProxyContext proxyContext)
	{
		if (proxyContext == null)
		{
			throw new ArgumentNullException("proxyContext");
		}
		Type underlyingType = Enum.GetUnderlyingType(value.GetType());
		return ToODataValue(Convert.ChangeType(value, underlyingType, CultureInfo.InvariantCulture), proxyContext);
	}

	public static object ToODataValue(object value, ProxyContext proxyContext)
	{
		if (proxyContext == null)
		{
			throw new ArgumentNullException("proxyContext");
		}
		value = AdjustType(value);
		if (value == null)
		{
			return value;
		}
		if (value == DBNull.Value)
		{
			return null;
		}
		Type type = value.GetType();
		if (ODataUtility.IsODataPrimitive(type))
		{
			return value;
		}
		ValueTypeConverter valueTypeConverter = ProxyMap.GetValueTypeConverter(type, proxyContext.ServiceHost);
		if (valueTypeConverter != null)
		{
			return valueTypeConverter.GetODataValue(value, proxyContext);
		}
		if (type == typeof(DataTable))
		{
			return ConvertDataTableToODataValue((DataTable)value, proxyContext);
		}
		if (value is IDictionary dict)
		{
			ODataCollectionValue oDataCollectionValue = new ODataCollectionValue();
			oDataCollectionValue.Items = ConvertDictionaryToODataValueItems(dict, proxyContext);
			return oDataCollectionValue;
		}
		Type elementType = ExpressionUtility.GetElementType(type);
		if (type == typeof(StringCollection) || (elementType != null && (ODataUtility.IsODataPrimitive(elementType) || ProxyMap.GetValueTypeConverter(elementType, proxyContext.ServiceHost) != null)))
		{
			return ToODataMultiValue((IEnumerable)value, elementType, proxyContext);
		}
		throw new ClientServiceException(Resources.GetString("CannotSerializeData", type.FullName));
	}

	internal static ODataCollectionValue ToODataMultiValue(IEnumerable collection, Type elementType, ProxyContext proxyContext)
	{
		if (proxyContext == null)
		{
			throw new ArgumentNullException("proxyContext");
		}
		if (collection == null)
		{
			return null;
		}
		ODataCollectionValue oDataCollectionValue = new ODataCollectionValue();
		oDataCollectionValue.Items = ToODataValueItems(collection, proxyContext);
		if (elementType != null)
		{
			IEdmTypeReference edmTypeReference = ClientCallableEdmModelBuilder.GetInstance(proxyContext).GetEdmTypeReference(elementType, proxyContext);
			if (edmTypeReference != null)
			{
				oDataCollectionValue.TypeName = Utility.GetCollectionTypeName(edmTypeReference.FullName());
			}
		}
		return oDataCollectionValue;
	}

	internal static ODataProperty ToODataProperty(RESTfulODataProperty property, ProxyContext proxyContext)
	{
		ODataProperty oDataProperty = new ODataProperty();
		oDataProperty.Name = property.Name;
		if (property.CollectionChildItemType != null)
		{
			oDataProperty.Value = ToODataMultiValue((IEnumerable)property.Value, property.CollectionChildItemType, proxyContext);
		}
		else
		{
			oDataProperty.Value = ToODataValue(property.Value, proxyContext);
		}
		return oDataProperty;
	}

	private static IEnumerable ToODataValueItems(IEnumerable collection, ProxyContext proxyContext)
	{
		foreach (object child in collection)
		{
			yield return ToODataValue(child, proxyContext);
		}
	}

	private static IEnumerable ConvertDictionaryToODataValueItems(IDictionary dict, ProxyContext proxyContext)
	{
		foreach (object objKey in dict.Keys)
		{
			if (objKey is string key)
			{
				yield return ConvertKeyValueToODataValue(key, dict[key], proxyContext);
			}
		}
	}

	private static ODataComplexValue ConvertKeyValueToODataValue(string key, object value, ProxyContext proxyContext)
	{
		value = AdjustType(value);
		string value2;
		string value3;
		if (value == null || value == DBNull.Value)
		{
			value2 = null;
			value3 = "Null";
		}
		else
		{
			Type type = value.GetType();
			if (ODataUtility.IsODataPrimitive(type))
			{
				value2 = GetPrimitiveStringValue(value);
				value3 = ODataUtility.GetPrimitiveResourceTypeName(type);
			}
			else
			{
				ValueTypeConverter valueTypeConverter = ProxyMap.GetValueTypeConverter(type, proxyContext.ServiceHost);
				if (valueTypeConverter == null)
				{
					throw new ClientServiceException(Resources.GetString("CannotSerializeData", type.FullName));
				}
				value3 = valueTypeConverter.TargetTypeScriptClientFullName;
				value2 = value.ToString();
			}
		}
		ODataComplexValue oDataComplexValue = new ODataComplexValue();
		oDataComplexValue.TypeName = "SP.KeyValue";
		ODataProperty[] properties = new ODataProperty[3]
		{
			new ODataProperty
			{
				Name = "Key",
				Value = key
			},
			new ODataProperty
			{
				Name = "Value",
				Value = value2
			},
			new ODataProperty
			{
				Name = "ValueType",
				Value = value3
			}
		};
		oDataComplexValue.Properties = properties;
		return oDataComplexValue;
	}

	private static ODataComplexValue ConvertDataTableToODataValue(DataTable value, ProxyContext proxyContext)
	{
		if (value == null)
		{
			throw new ArgumentNullException("value");
		}
		if (proxyContext == null)
		{
			throw new ArgumentNullException("proxyContext");
		}
		ODataComplexValue oDataComplexValue = new ODataComplexValue();
		oDataComplexValue.TypeName = "SP.SimpleDataTable";
		ODataProperty oDataProperty = new ODataProperty();
		oDataProperty.Name = "Rows";
		ODataCollectionValue oDataCollectionValue = new ODataCollectionValue();
		oDataCollectionValue.Items = DataRowCollectionAsEnumerable(value.Rows, proxyContext);
		oDataProperty.Value = oDataCollectionValue;
		oDataComplexValue.Properties = new ODataProperty[1] { oDataProperty };
		return oDataComplexValue;
	}

	private static IEnumerable DataRowCollectionAsEnumerable(DataRowCollection rows, ProxyContext proxyContext)
	{
		foreach (DataRow row in rows)
		{
			yield return ConvertDataRowToODataValue(row, proxyContext);
		}
	}

	private static ODataComplexValue ConvertDataRowToODataValue(DataRow row, ProxyContext proxyContext)
	{
		ODataComplexValue oDataComplexValue = new ODataComplexValue();
		oDataComplexValue.TypeName = "SP.SimpleDataRow";
		ODataProperty oDataProperty = new ODataProperty();
		oDataProperty.Name = "Cells";
		ODataCollectionValue oDataCollectionValue = new ODataCollectionValue();
		oDataCollectionValue.Items = ConvertDataRow(row, proxyContext);
		oDataProperty.Value = oDataCollectionValue;
		oDataComplexValue.Properties = new ODataProperty[1] { oDataProperty };
		return oDataComplexValue;
	}

	private static IEnumerable<ODataComplexValue> ConvertDataRow(DataRow row, ProxyContext proxyContext)
	{
		foreach (DataColumn column in row.Table.Columns)
		{
			string key = column.ColumnName;
			object value = row[column];
			yield return ConvertKeyValueToODataValue(key, value, proxyContext);
		}
	}

	internal static object AdjustType(object value)
	{
		if (value == null)
		{
			return value;
		}
		if (value == DBNull.Value)
		{
			return null;
		}
		Type type = value.GetType();
		if (type.IsEnum)
		{
			Type underlyingType = Enum.GetUnderlyingType(type);
			return AdjustType(Convert.ChangeType(value, underlyingType, CultureInfo.InvariantCulture));
		}
		if (type == typeof(ushort))
		{
			return Convert.ChangeType(value, typeof(int), CultureInfo.InvariantCulture);
		}
		if (type == typeof(uint))
		{
			return Convert.ChangeType(value, typeof(long), CultureInfo.InvariantCulture);
		}
		if (type == typeof(ulong))
		{
			return Convert.ChangeType(value, typeof(long), CultureInfo.InvariantCulture);
		}
		if (type == typeof(Uri))
		{
			return ((Uri)value).OriginalString;
		}
		if (type == typeof(char))
		{
			return value.ToString();
		}
		return value;
	}
}
