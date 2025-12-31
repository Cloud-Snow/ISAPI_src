using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Data;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;
using System.Xml;
using Microsoft.Data.Edm;
using Microsoft.Data.OData;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Client.Rest;

internal static class ODataSerializeUtility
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
		return ToODataValue(value, proxyContext, ignoreNullPropertiesFromResponse: false);
	}

	public static object ToODataValue(object value, ProxyContext proxyContext, bool ignoreNullPropertiesFromResponse)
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
			return GetODataValue(value, valueTypeConverter, proxyContext, ignoreNullPropertiesFromResponse);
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

	internal static void Write(object value, ServerStub serverStub, Uri path, ODataWriter writer, RESTfulQuery query, ProxyContext proxyContext)
	{
		if (value == null)
		{
			throw new ArgumentNullException("value");
		}
		if (serverStub == null)
		{
			throw new ArgumentNullException("serverStub");
		}
		if (writer == null)
		{
			throw new ArgumentNullException("writer");
		}
		if (query == null)
		{
			throw new ArgumentNullException("query");
		}
		if (proxyContext == null)
		{
			throw new ArgumentNullException("proxyContext");
		}
		using IClientServiceMonitoredScope clientServiceMonitoredScope = proxyContext.ServiceHost.CreateMonitoredScope(serverStub.TargetType, "_SerializeToOData");
		try
		{
			RESTfulODataWriter writer2 = new ODataWriterWrapper(writer, proxyContext);
			if (serverStub.TryWriteToODataWriter(value, path, writer2, query, proxyContext))
			{
				if (serverStub.IsFeed && query.InlineCount.HasValue && query.InlineCount.Value && !serverStub.FeedCustomWriteSupportInlineCount)
				{
					proxyContext.ServiceHost.SendTraceTag(6555615u, TraceLevel.Warning, "The request specified $inlinecount but {0} does not support $inlinecount", serverStub.TargetTypeScriptClientFullName);
				}
			}
			else if (serverStub.IsFeed)
			{
				WriteAsFeed(value, serverStub, writer, query, proxyContext);
			}
			else
			{
				WriteAsEntityWithMonitoredScope(value, serverStub, path, writer, query, proxyContext);
			}
		}
		catch (Exception exception)
		{
			clientServiceMonitoredScope.LogException(exception);
			throw;
		}
	}

	private static void WriteAsFeed(object value, ServerStub serverStub, ODataWriter writer, RESTfulQuery query, ProxyContext proxyContext)
	{
		RESTfulQueryResult rESTfulQueryResult = serverStub.GetRESTfulQueryResult(value, query);
		IEnumerable enumerable;
		if (rESTfulQueryResult == null)
		{
			serverStub.OnRESTfulQuerying(value, query);
			enumerable = value as IEnumerable;
			if (enumerable != null)
			{
				RestClientQueryableExpression restClientQueryableExpression = query.QueryableExpression;
				if (restClientQueryableExpression == null)
				{
					restClientQueryableExpression = new RestClientQueryableExpression();
				}
				enumerable = serverStub.Process(enumerable, restClientQueryableExpression, proxyContext);
			}
		}
		else
		{
			enumerable = rESTfulQueryResult;
		}
		ODataFeed oDataFeed = new ODataFeed();
		oDataFeed.Id = Utility.GetUniqueODataId();
		if (ODataMetadataHelper.IsJsonLight(proxyContext.MetadataLevel))
		{
			JsonLightUtility.LightupJsonLightWriter(query, oDataFeed, value, proxyContext);
		}
		if (enumerable != null && query.InlineCount.HasValue && query.InlineCount.Value)
		{
			if (rESTfulQueryResult != null && rESTfulQueryResult.InlineCount.HasValue)
			{
				oDataFeed.Count = rESTfulQueryResult.InlineCount.Value;
			}
			else
			{
				long num = 0L;
				foreach (object item in enumerable)
				{
					if (item != null)
					{
						num++;
					}
				}
				oDataFeed.Count = num;
			}
		}
		if (rESTfulQueryResult != null && !string.IsNullOrEmpty(rESTfulQueryResult.NextPageSkipToken))
		{
			NameValueCollection nameValueCollection = new NameValueCollection();
			nameValueCollection["$skiptoken"] = rESTfulQueryResult.NextPageSkipToken;
			Uri currentRestUri = Utility.GetCurrentRestUri(proxyContext, nameValueCollection);
			oDataFeed.NextPageLink = currentRestUri;
		}
		else if (rESTfulQueryResult != null && rESTfulQueryResult.NextLink != null)
		{
			oDataFeed.NextPageLink = rESTfulQueryResult.NextLink;
		}
		if (rESTfulQueryResult != null && rESTfulQueryResult.DeltaLink != null)
		{
			oDataFeed.DeltaLink = rESTfulQueryResult.DeltaLink;
		}
		foreach (ODataInstanceAnnotation oDataInstanceAnnotation in GetODataInstanceAnnotations(value, serverStub, proxyContext))
		{
			oDataFeed.InstanceAnnotations.Add(oDataInstanceAnnotation);
		}
		writer.WriteStart(oDataFeed);
		if (enumerable != null)
		{
			RESTfulQuery rESTfulQuery = new RESTfulQuery();
			rESTfulQuery.Expand = query.Expand;
			rESTfulQuery.Select = query.Select;
			foreach (object item2 in enumerable)
			{
				if (item2 != null)
				{
					ServerStub serverStub2 = ProxyMap.GetServerStub(item2.GetType(), proxyContext.ServiceHost);
					if (serverStub2 != null)
					{
						Write(item2, serverStub2, null, writer, rESTfulQuery, proxyContext);
					}
				}
			}
		}
		writer.WriteEnd();
	}

	private static void WriteAsEntityWithMonitoredScope(object value, ServerStub serverStub, Uri path, ODataWriter writer, RESTfulQuery query, ProxyContext proxyContext)
	{
		using IClientServiceMonitoredScope clientServiceMonitoredScope = proxyContext.ServiceHost.CreateMonitoredScope(serverStub.TargetType, "_WriteAsEntity");
		try
		{
			WriteAsEntity(value, serverStub, path, writer, query, proxyContext);
		}
		catch (Exception exception)
		{
			clientServiceMonitoredScope.LogException(exception);
			throw;
		}
	}

	private static void WriteAsEntity(object value, ServerStub serverStub, Uri path, ODataWriter writer, RESTfulQuery query, ProxyContext proxyContext)
	{
		serverStub.OnRESTfulQuerying(value, query);
		ODataEntry oDataEntry = new ODataEntry();
		if (ODataMetadataHelper.IsJsonLight(proxyContext.MetadataLevel))
		{
			JsonLightUtility.LightupJsonLightWriter(oDataEntry, value, proxyContext, null);
		}
		if (path == null)
		{
			using IClientServiceMonitoredScope clientServiceMonitoredScope = proxyContext.ServiceHost.CreateMonitoredScope(serverStub.TargetType, "_GetObjectUrlPath");
			try
			{
				path = serverStub.GetObjectUrlPath(value);
			}
			catch (Exception exception)
			{
				clientServiceMonitoredScope.LogException(exception);
				throw;
			}
		}
		if (path == null)
		{
			path = new Uri(serverStub.TargetTypeScriptClientFullName + Guid.NewGuid().ToString(), UriKind.Relative);
		}
		oDataEntry.Id = new Uri(proxyContext.ServiceHost.ServiceBaseUriWithPathPartition, path.ToString()).ToString();
		oDataEntry.EditLink = path;
		oDataEntry.TypeName = serverStub.TargetTypeScriptClientFullName;
		if (ODataMetadataHelper.ShouldAddTypeNameAnnotation(proxyContext.MetadataLevel))
		{
			oDataEntry.SetAnnotation(new SerializationTypeNameAnnotation
			{
				TypeName = serverStub.TargetTypeScriptClientFullName
			});
		}
		string text = null;
		using (IClientServiceMonitoredScope clientServiceMonitoredScope2 = proxyContext.ServiceHost.CreateMonitoredScope(serverStub.TargetType, "_GetETag"))
		{
			try
			{
				text = serverStub.GetObjectETagHttpHeaderValue(value);
			}
			catch (Exception exception2)
			{
				clientServiceMonitoredScope2.LogException(exception2);
				throw;
			}
		}
		if (!string.IsNullOrEmpty(text))
		{
			oDataEntry.ETag = text;
		}
		using (proxyContext.CreatePerformanceMarkerScope(Utility.GetMonitoredScopeName(serverStub.TargetType, "_WriteAsEntity")))
		{
			oDataEntry.Properties = GetODataScalarProperties(value, serverStub, query, proxyContext, includeExpandoField: true);
			foreach (ODataInstanceAnnotation oDataInstanceAnnotation in GetODataInstanceAnnotations(value, serverStub, proxyContext))
			{
				oDataEntry.InstanceAnnotations.Add(oDataInstanceAnnotation);
			}
			writer.WriteStart(oDataEntry);
			WriteNavigationProperties(value, serverStub, path, writer, query, proxyContext);
			writer.WriteEnd();
		}
	}

	internal static void WriteNavigationProperties(object value, ServerStub serverStub, Uri path, ODataWriter writer, RESTfulQuery query, ProxyContext proxyContext)
	{
		foreach (PropertyInformation value2 in serverStub.GetAllPropertyInfos(proxyContext).Values)
		{
			if (value2.IsStatic || (value2.PropertyODataType != ODataType.Entity && value2.PropertyODataType != ODataType.Feed) || !query.ShouldSelectProperty(value2.Name, ODataMetadataHelper.ShouldExcludeNavigationLinkFromDefaultRetrival(proxyContext.MetadataLevel)))
			{
				continue;
			}
			ODataNavigationLink oDataNavigationLink = new ODataNavigationLink();
			oDataNavigationLink.IsCollection = value2.PropertyODataType == ODataType.Feed;
			Uri uri = Utility.AppendRelativeUrl(path, value2.Name);
			oDataNavigationLink.Name = value2.Name;
			oDataNavigationLink.Url = uri;
			if (ODataMetadataHelper.IsJsonLight(proxyContext.MetadataLevel))
			{
				oDataNavigationLink.AssociationLinkUrl = null;
			}
			writer.WriteStart(oDataNavigationLink);
			if (query.ShouldExpandProperty(value2.Name))
			{
				proxyContext.BeginPerformanceMarker(value2.Name);
				object property = serverStub.GetProperty(value, value2.Name, proxyContext);
				proxyContext.EndPerformanceMarker(value2.Name);
				if (property != null)
				{
					ServerStub serverStub2 = ProxyMap.GetServerStub(property.GetType(), proxyContext.ServiceHost);
					if (serverStub2 != null)
					{
						Write(property, serverStub2, uri, writer, query.CreateQueryForProperty(value2.Name), proxyContext);
					}
				}
			}
			writer.WriteEnd();
		}
	}

	internal static IEnumerable<ODataInstanceAnnotation> GetODataInstanceAnnotations(object value, ServerStub serverStub, ProxyContext proxyContext)
	{
		foreach (InstanceAnnotationInformation instanceAnnotationInformation in serverStub.GetAllInstanceAnnotations(proxyContext).Values)
		{
			object instanceAnnotationValue = serverStub.GetInstanceAnnotation(value, instanceAnnotationInformation.FullName, proxyContext);
			if (instanceAnnotationValue != null)
			{
				yield return new ODataInstanceAnnotation(instanceAnnotationInformation.FullName, new ODataPrimitiveValue(instanceAnnotationValue));
			}
		}
	}

	internal static IEnumerable<ODataProperty> GetODataScalarProperties(object value, ServerStub serverStub, RESTfulQuery query, ProxyContext proxyContext, bool includeExpandoField)
	{
		foreach (PropertyInformation propInfo in serverStub.GetAllPropertyInfos(proxyContext).Values)
		{
			if (!propInfo.IsStatic && ODataUtility.IsScalarProperty(propInfo) && query.ShouldSelectProperty(propInfo.Name, propInfo.ExcludeFromDefaultRetrieval))
			{
				proxyContext.BeginPerformanceMarker(propInfo.Name);
				object propValue = serverStub.GetProperty(value, propInfo.Name, proxyContext);
				proxyContext.EndPerformanceMarker(propInfo.Name);
				if (propInfo.RESTfulPropertyType != null)
				{
					propValue = Convert.ChangeType(propValue, propInfo.RESTfulPropertyType, CultureInfo.InvariantCulture);
				}
				ODataProperty item = new ODataProperty
				{
					Name = propInfo.Name,
					Value = ToODataValue(propValue, proxyContext, serverStub.IgnoreNullPropertiesFromResponse)
				};
				if (!serverStub.IgnoreNullPropertiesFromResponse || item.Value != null)
				{
					yield return item;
				}
			}
		}
		if (includeExpandoField)
		{
			proxyContext.BeginPerformanceMarker("_GetExpandoFieldNames");
			string[] fieldNames = serverStub.GetExpandoFieldNames(value);
			proxyContext.EndPerformanceMarker("_GetExpandoFieldNames");
			if (fieldNames != null)
			{
				bool checkedGetFieldValue = false;
				try
				{
					string[] array = fieldNames;
					foreach (string fieldName in array)
					{
						string normalizedPropertyName = ODataUtility.NormalizePropertyName(fieldName);
						bool useNormalizedPropertyName = normalizedPropertyName != fieldName;
						if (!serverStub.HasProperty(fieldName) && (!useNormalizedPropertyName || !serverStub.HasProperty(normalizedPropertyName)) && (query.ShouldSelectProperty(fieldName) || (useNormalizedPropertyName && query.ShouldSelectProperty(normalizedPropertyName))))
						{
							if (!checkedGetFieldValue)
							{
								checkedGetFieldValue = true;
								serverStub.CheckBlockedMethod("GetFieldValue", proxyContext);
							}
							proxyContext.BeginPerformanceMarker("Field " + fieldName);
							object fieldValue = serverStub.GetExpandoFieldValue(value, fieldName);
							proxyContext.EndPerformanceMarker("Field " + fieldName);
							ODataProperty item2 = new ODataProperty
							{
								Name = normalizedPropertyName,
								Value = ToODataValue(fieldValue, proxyContext, serverStub.IgnoreNullPropertiesFromResponse)
							};
							if (!serverStub.IgnoreNullPropertiesFromResponse || item2.Value != null)
							{
								yield return item2;
							}
						}
					}
				}
				finally
				{
				}
			}
		}
		if (serverStub.CollectionChildItemType != null && value is IEnumerable collection)
		{
			IEnumerable enu = serverStub.EnumerateChildItems(collection, proxyContext);
			ODataProperty item3 = new ODataProperty
			{
				Name = "Items",
				Value = ToODataMultiValue(enu, serverStub.CollectionChildItemType, proxyContext)
			};
			if (!serverStub.IgnoreNullPropertiesFromResponse || item3.Value != null)
			{
				yield return item3;
			}
		}
	}

	internal static ODataComplexValue GetODataValue(object value, ValueTypeConverter valueTypeConverter, ProxyContext proxyContext)
	{
		return GetODataValue(value, valueTypeConverter, proxyContext, ignoreNullPropertiesFromResponse: false);
	}

	internal static ODataComplexValue GetODataValue(object value, ValueTypeConverter valueTypeConverter, ProxyContext proxyContext, bool ignoreNullPropertiesFromResponse)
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
		oDataComplexValue.Properties = GetODataProperties(value, valueTypeConverter, proxyContext, ignoreNullPropertiesFromResponse);
		oDataComplexValue.TypeName = valueTypeConverter.TargetTypeScriptClientFullName;
		return oDataComplexValue;
	}

	private static IEnumerable<ODataProperty> GetODataProperties(object value, ValueTypeConverter valueTypeConverter, ProxyContext proxyContext)
	{
		return GetODataProperties(value, valueTypeConverter, proxyContext, ignoreNullPropertiesFromResponse: false);
	}

	private static IEnumerable<ODataProperty> GetODataProperties(object value, ValueTypeConverter valueTypeConverter, ProxyContext proxyContext, bool ignoreNullPropertiesFromResponse)
	{
		IEnumerable<PropertyInformation> propInfos = valueTypeConverter.GetAllPropertyInfos(proxyContext).Values;
		foreach (PropertyInformation propInfo in propInfos)
		{
			if (!(propInfo.PropertyType != null) || propInfo.PropertyType.Equals(typeof(Stream)))
			{
				continue;
			}
			object propValue = valueTypeConverter.GetProperty(value, propInfo.Name, proxyContext);
			if (propValue == null && propInfo.PropertyODataType == ODataType.MultiValue)
			{
				if (propInfo.PropertyType.GetConstructor(Type.EmptyTypes) != null)
				{
					propValue = Activator.CreateInstance(propInfo.PropertyType);
				}
				else
				{
					Type elementType = ExpressionUtility.GetElementType(propInfo.PropertyType);
					propValue = Array.CreateInstance(elementType, 0);
				}
			}
			if (propInfo.RESTfulPropertyType != null)
			{
				propValue = Convert.ChangeType(propValue, propInfo.RESTfulPropertyType, CultureInfo.InvariantCulture);
			}
			ODataProperty item = new ODataProperty
			{
				Name = propInfo.Name,
				Value = ToODataValue(propValue, proxyContext, ignoreNullPropertiesFromResponse)
			};
			if (!ignoreNullPropertiesFromResponse || item.Value != null)
			{
				yield return item;
			}
		}
		if (valueTypeConverter.CollectionChildItemType != null && value is IEnumerable collection)
		{
			ODataCollectionValue multiValue = ToODataMultiValue(collection, valueTypeConverter.CollectionChildItemType, proxyContext);
			string propName = valueTypeConverter.ChildItemsName;
			if (propName == null)
			{
				propName = "Items";
			}
			ODataProperty item2 = new ODataProperty
			{
				Name = propName,
				Value = multiValue
			};
			if (!ignoreNullPropertiesFromResponse || item2.Value != null)
			{
				yield return item2;
			}
		}
	}
}
