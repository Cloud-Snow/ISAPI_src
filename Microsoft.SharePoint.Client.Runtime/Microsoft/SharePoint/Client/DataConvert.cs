using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Xml;
using Microsoft.SharePoint.Client.Mime;

namespace Microsoft.SharePoint.Client;

public static class DataConvert
{
	private delegate void WriteValueHandler(XmlWriter writer, object objValue);

	private static Dictionary<Type, WriteValueHandler> s_writeValueHandlers;

	private static Dictionary<Type, string> s_writeValueTypeNames;

	private static WriteValueHandler s_writeValueEnum;

	private static Dictionary<string, Type> s_strongTypedArrayElementTypeNames;

	internal static Dictionary<string, Type> StrongTypedArrayElementTypeNames => s_strongTypedArrayElementTypeNames;

	static DataConvert()
	{
		s_writeValueHandlers = new Dictionary<Type, WriteValueHandler>();
		s_writeValueTypeNames = new Dictionary<Type, string>();
		s_writeValueHandlers[typeof(bool)] = WriteValue_Boolean;
		s_writeValueTypeNames[typeof(bool)] = "Boolean";
		s_writeValueHandlers[typeof(char)] = WriteValue_Char;
		s_writeValueTypeNames[typeof(char)] = "Char";
		s_writeValueHandlers[typeof(byte)] = WriteValue_Byte;
		s_writeValueTypeNames[typeof(byte)] = "Byte";
		s_writeValueHandlers[typeof(sbyte)] = WriteValue_SByte;
		s_writeValueTypeNames[typeof(sbyte)] = "SByte";
		s_writeValueHandlers[typeof(short)] = WriteValue_Int16;
		s_writeValueTypeNames[typeof(short)] = "Int16";
		s_writeValueHandlers[typeof(ushort)] = WriteValue_UInt16;
		s_writeValueTypeNames[typeof(ushort)] = "UInt16";
		s_writeValueHandlers[typeof(int)] = WriteValue_Int32;
		s_writeValueTypeNames[typeof(int)] = "Int32";
		s_writeValueHandlers[typeof(uint)] = WriteValue_UInt32;
		s_writeValueTypeNames[typeof(uint)] = "UInt32";
		s_writeValueHandlers[typeof(long)] = WriteValue_Int64;
		s_writeValueTypeNames[typeof(long)] = "Int64";
		s_writeValueHandlers[typeof(ulong)] = WriteValue_UInt64;
		s_writeValueTypeNames[typeof(ulong)] = "UInt64";
		s_writeValueHandlers[typeof(float)] = WriteValue_Single;
		s_writeValueTypeNames[typeof(float)] = "Single";
		s_writeValueHandlers[typeof(double)] = WriteValue_Double;
		s_writeValueTypeNames[typeof(double)] = "Double";
		s_writeValueHandlers[typeof(decimal)] = WriteValue_Decimal;
		s_writeValueTypeNames[typeof(decimal)] = "Decimal";
		s_writeValueHandlers[typeof(TimeSpan)] = WriteValue_TimeSpan;
		s_writeValueTypeNames[typeof(TimeSpan)] = "TimeSpan";
		s_writeValueHandlers[typeof(DateTime)] = WriteValue_DateTime;
		s_writeValueTypeNames[typeof(DateTime)] = "DateTime";
		s_writeValueHandlers[typeof(Guid)] = WriteValue_Guid;
		s_writeValueTypeNames[typeof(Guid)] = "Guid";
		s_writeValueHandlers[typeof(string)] = WriteValue_String;
		s_writeValueTypeNames[typeof(string)] = "String";
		s_writeValueHandlers[typeof(byte[])] = WriteValue_ByteArray;
		s_writeValueTypeNames[typeof(byte[])] = "Base64Binary";
		s_writeValueHandlers[typeof(StringCollection)] = WriteValue_StringCollection;
		s_writeValueTypeNames[typeof(StringCollection)] = "Array";
		s_writeValueEnum = WriteValue_Enum;
		s_strongTypedArrayElementTypeNames = new Dictionary<string, Type>();
		s_strongTypedArrayElementTypeNames["Boolean"] = typeof(bool);
		s_strongTypedArrayElementTypeNames["Char"] = typeof(char);
		s_strongTypedArrayElementTypeNames["Byte"] = typeof(byte);
		s_strongTypedArrayElementTypeNames["SByte"] = typeof(sbyte);
		s_strongTypedArrayElementTypeNames["Int16"] = typeof(short);
		s_strongTypedArrayElementTypeNames["UInt16"] = typeof(ushort);
		s_strongTypedArrayElementTypeNames["Int32"] = typeof(int);
		s_strongTypedArrayElementTypeNames["UInt32"] = typeof(uint);
		s_strongTypedArrayElementTypeNames["Int64"] = typeof(long);
		s_strongTypedArrayElementTypeNames["UInt64"] = typeof(ulong);
		s_strongTypedArrayElementTypeNames["DateTime"] = typeof(DateTime);
		s_strongTypedArrayElementTypeNames["Single"] = typeof(float);
		s_strongTypedArrayElementTypeNames["Double"] = typeof(double);
		s_strongTypedArrayElementTypeNames["Decimal"] = typeof(decimal);
		s_strongTypedArrayElementTypeNames["Guid"] = typeof(Guid);
		s_strongTypedArrayElementTypeNames["String"] = typeof(string);
		s_strongTypedArrayElementTypeNames["TimeSpan"] = typeof(TimeSpan);
	}

	internal static string GetTypeName(Type type)
	{
		return s_writeValueTypeNames[type];
	}

	public static void WriteDictionaryToXml(XmlWriter writer, Dictionary<string, object> dict, string topLevelElementTagName, string[] keys, SerializationContext serializationContext)
	{
		if (!string.IsNullOrEmpty(topLevelElementTagName))
		{
			writer.WriteStartElement(topLevelElementTagName);
		}
		foreach (KeyValuePair<string, object> item in dict)
		{
			if (keys == null || Array.IndexOf(keys, item.Key) >= 0)
			{
				writer.WriteStartElement("Property");
				writer.WriteAttributeString("Name", item.Key.ToString());
				object value = item.Value;
				WriteValueToXmlElement(writer, value, serializationContext);
				writer.WriteEndElement();
			}
		}
		if (!string.IsNullOrEmpty(topLevelElementTagName))
		{
			writer.WriteEndElement();
		}
	}

	private static void WriteValue_Boolean(XmlWriter writer, object objValue)
	{
		writer.WriteValue((bool)objValue);
	}

	private static void WriteValue_Char(XmlWriter writer, object objValue)
	{
		writer.WriteValue(((char)objValue).ToString());
	}

	private static void WriteValue_Byte(XmlWriter writer, object objValue)
	{
		byte value = (byte)objValue;
		writer.WriteValue(value);
	}

	private static void WriteValue_ByteArray(XmlWriter writer, object objValue)
	{
		byte[] value = (byte[])objValue;
		writer.WriteValue(value);
	}

	private static void WriteValue_SByte(XmlWriter writer, object objValue)
	{
		sbyte value = (sbyte)objValue;
		writer.WriteValue(value);
	}

	private static void WriteValue_Int16(XmlWriter writer, object objValue)
	{
		short value = (short)objValue;
		writer.WriteValue(value);
	}

	private static void WriteValue_UInt16(XmlWriter writer, object objValue)
	{
		ushort value = (ushort)objValue;
		writer.WriteValue(value);
	}

	private static void WriteValue_Int32(XmlWriter writer, object objValue)
	{
		writer.WriteValue((int)objValue);
	}

	private static void WriteValue_UInt32(XmlWriter writer, object objValue)
	{
		uint num = (uint)objValue;
		writer.WriteValue(num);
	}

	private static void WriteValue_Int64(XmlWriter writer, object objValue)
	{
		long value = (long)objValue;
		writer.WriteValue(value);
	}

	private static void WriteValue_UInt64(XmlWriter writer, object objValue)
	{
		writer.WriteString(((ulong)objValue).ToString(CultureInfo.InvariantCulture));
	}

	private static void WriteValue_Single(XmlWriter writer, object objValue)
	{
		float value = (float)objValue;
		writer.WriteValue(value);
	}

	private static void WriteValue_Double(XmlWriter writer, object objValue)
	{
		double value = (double)objValue;
		writer.WriteValue(value);
	}

	private static void WriteValue_Decimal(XmlWriter writer, object objValue)
	{
		decimal value = (decimal)objValue;
		writer.WriteValue(value);
	}

	private static void WriteValue_TimeSpan(XmlWriter writer, object objValue)
	{
		TimeSpan timeSpan = (TimeSpan)objValue;
		writer.WriteValue(timeSpan);
	}

	private static void WriteValue_DateTime(XmlWriter writer, object objValue)
	{
		string text = ((DateTime)objValue).ToString("o", CultureInfo.InvariantCulture);
		writer.WriteString(text);
	}

	private static void WriteValue_Guid(XmlWriter writer, object objValue)
	{
		writer.WriteString(((Guid)objValue).ToString("B"));
	}

	private static void WriteValue_String(XmlWriter writer, object objValue)
	{
		string text = (string)objValue;
		writer.WriteString(text);
	}

	private static void WriteValue_Enum(XmlWriter writer, object objValue)
	{
		Type underlyingType = Enum.GetUnderlyingType(objValue.GetType());
		object value = Convert.ChangeType(objValue, underlyingType, CultureInfo.InvariantCulture);
		writer.WriteValue(value);
	}

	private static void WriteValue_StringCollection(XmlWriter writer, object objValue)
	{
		StringCollection stringCollection = (StringCollection)objValue;
		StringEnumerator enumerator = stringCollection.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				if (current != null)
				{
					writer.WriteStartElement("Object");
					writer.WriteAttributeString("Type", typeof(string).FullName);
					writer.WriteString(current);
					writer.WriteEndElement();
				}
			}
		}
		finally
		{
			if (enumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
	}

	public static void WriteValueToXmlElement(XmlWriter writer, object objValue, SerializationContext serializationContext)
	{
		if (writer == null)
		{
			throw new ArgumentNullException("writer");
		}
		if (serializationContext == null)
		{
			throw new ArgumentNullException("serializationContext");
		}
		if (objValue == null)
		{
			writer.WriteAttributeString("Type", "Null");
			return;
		}
		if (objValue is ClientObject)
		{
			ClientObject clientObject = (ClientObject)objValue;
			if (clientObject.Path == null)
			{
				throw new ClientRequestException(Resources.GetString("NoObjectPathAssociatedWithObject"));
			}
			writer.WriteAttributeString("ObjectPathId", clientObject.Path.Id.ToString(CultureInfo.InvariantCulture));
			serializationContext.AddClientObject(clientObject);
			return;
		}
		if (objValue is ClientValueObject)
		{
			ClientValueObject clientValueObject = (ClientValueObject)objValue;
			writer.WriteAttributeString("TypeId", clientValueObject.TypeId);
			if (!clientValueObject.CustomWriteToXml(writer, serializationContext))
			{
				clientValueObject.WriteToXml(writer, serializationContext);
			}
			return;
		}
		if (objValue is Stream)
		{
			Stream stream = (Stream)objValue;
			writer.WriteAttributeString("Type", "Binary");
			writer.WriteStartElement(MtomGlobals.XopIncludeLocalName);
			string text = "http://sharepoint.microsoft.com/" + ClientRequest.NextSequenceId.ToString(CultureInfo.InvariantCulture);
			serializationContext.AddStream(new StreamInfo(text, stream));
			writer.WriteAttributeString(MtomGlobals.XopIncludeHrefLocalName, "cid:" + text);
			writer.WriteEndElement();
			return;
		}
		WriteValueHandler value = null;
		if (s_writeValueHandlers.TryGetValue(objValue.GetType(), out value))
		{
			writer.WriteAttributeString("Type", s_writeValueTypeNames[objValue.GetType()]);
			value(writer, objValue);
			return;
		}
		if (objValue.GetType().IsArray)
		{
			writer.WriteAttributeString("Type", "Array");
			{
				foreach (object item in (Array)objValue)
				{
					writer.WriteStartElement("Object");
					WriteValueToXmlElement(writer, item, serializationContext);
					writer.WriteEndElement();
				}
				return;
			}
		}
		if (objValue is IDictionary)
		{
			writer.WriteAttributeString("Type", "Dictionary");
			IDictionary dictionary = objValue as IDictionary;
			IDictionaryEnumerator enumerator2 = dictionary.GetEnumerator();
			while (enumerator2.MoveNext())
			{
				object value2 = enumerator2.Value;
				if (CouldSerializeDictionaryEntry(value2) && enumerator2.Key is string)
				{
					writer.WriteStartElement("Property");
					writer.WriteAttributeString("Name", (string)enumerator2.Key);
					WriteValueToXmlElement(writer, enumerator2.Value, serializationContext);
					writer.WriteEndElement();
				}
			}
			return;
		}
		if (typeof(IEnumerable).IsAssignableFrom(objValue.GetType()) && ExpressionUtility.GetElementType(objValue.GetType()) != null)
		{
			writer.WriteAttributeString("Type", "Array");
			{
				foreach (object item2 in (IEnumerable)objValue)
				{
					writer.WriteStartElement("Object");
					WriteValueToXmlElement(writer, item2, serializationContext);
					writer.WriteEndElement();
				}
				return;
			}
		}
		Type type = objValue.GetType();
		if (type.IsEnum)
		{
			writer.WriteAttributeString("Type", "Enum");
			s_writeValueEnum(writer, objValue);
		}
		else
		{
			writer.WriteAttributeString("Type", "Unspecified");
			writer.WriteString(objValue.ToString());
		}
	}

	private static bool CouldSerializeDictionaryEntry(object objValue)
	{
		if (objValue == null)
		{
			return true;
		}
		if (objValue is ClientObject || objValue is ClientValueObject)
		{
			return true;
		}
		Type type = objValue.GetType();
		if (type.IsPrimitive || type.IsEnum || type == typeof(Guid) || type == typeof(decimal) || type == typeof(TimeSpan) || type == typeof(DateTime) || type == typeof(string))
		{
			return true;
		}
		if (type.IsArray)
		{
			Type elementType = type.GetElementType();
			if (elementType.IsPrimitive || elementType.IsEnum || elementType == typeof(Guid) || elementType == typeof(decimal) || elementType == typeof(DateTime) || elementType == typeof(TimeSpan) || elementType == typeof(string))
			{
				return true;
			}
		}
		return false;
	}

	internal static void GetTypeNameOrTypeId(Type type, out string typeName, out string typeId)
	{
		typeName = null;
		typeId = null;
		if (type.IsEnum)
		{
			type = Enum.GetUnderlyingType(type);
		}
		if (type.IsPrimitive || type == typeof(string) || type == typeof(decimal) || type == typeof(DateTime))
		{
			typeName = GetTypeName(type);
			return;
		}
		ScriptTypeAttribute scriptTypeAttribute = (ScriptTypeAttribute)Attribute.GetCustomAttribute(type, typeof(ScriptTypeAttribute));
		if (scriptTypeAttribute != null)
		{
			typeId = scriptTypeAttribute.ServerTypeId;
		}
	}
}
