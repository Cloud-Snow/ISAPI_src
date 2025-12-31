using System;
using System.Collections.Generic;
using System.IO;
using Microsoft.Data.Edm;
using Microsoft.Data.Edm.Library;

namespace Microsoft.SharePoint.Client.Rest;

internal static class EdmTypeUtility
{
	private static Dictionary<Type, IEdmPrimitiveTypeReference> s_EdmPrimitiveTypeReferenceMap;

	private static Dictionary<Type, IEdmPrimitiveTypeReference> s_NullableEdmPrimitiveTypeReferenceMap;

	private static Dictionary<string, Type> s_EdmPrimitiveTypeNameToTypeMap;

	private static Dictionary<string, IEdmPrimitiveTypeReference> s_EdmPrimitiveTypeNameToTypeReferenceMap;

	private static Dictionary<Type, IEdmPrimitiveTypeReference> EdmPrimitiveTypeReferenceMap
	{
		get
		{
			Dictionary<Type, IEdmPrimitiveTypeReference> dictionary = s_EdmPrimitiveTypeReferenceMap;
			if (dictionary == null)
			{
				dictionary = new Dictionary<Type, IEdmPrimitiveTypeReference>();
				dictionary[typeof(bool)] = EdmCoreModel.Instance.GetBoolean(isNullable: false);
				dictionary[typeof(byte)] = EdmCoreModel.Instance.GetByte(isNullable: false);
				dictionary[typeof(sbyte)] = EdmCoreModel.Instance.GetSByte(isNullable: false);
				dictionary[typeof(short)] = EdmCoreModel.Instance.GetInt16(isNullable: false);
				dictionary[typeof(ushort)] = EdmCoreModel.Instance.GetInt32(isNullable: false);
				dictionary[typeof(int)] = EdmCoreModel.Instance.GetInt32(isNullable: false);
				dictionary[typeof(uint)] = EdmCoreModel.Instance.GetInt64(isNullable: false);
				dictionary[typeof(long)] = EdmCoreModel.Instance.GetInt64(isNullable: false);
				dictionary[typeof(ulong)] = EdmCoreModel.Instance.GetInt64(isNullable: false);
				dictionary[typeof(float)] = EdmCoreModel.Instance.GetSingle(isNullable: false);
				dictionary[typeof(double)] = EdmCoreModel.Instance.GetDouble(isNullable: false);
				dictionary[typeof(DateTime)] = EdmCoreModel.Instance.GetPrimitive(EdmPrimitiveTypeKind.DateTime, isNullable: false);
				dictionary[typeof(TimeSpan)] = EdmCoreModel.Instance.GetPrimitive(EdmPrimitiveTypeKind.Time, isNullable: false);
				dictionary[typeof(Guid)] = EdmCoreModel.Instance.GetGuid(isNullable: false);
				dictionary[typeof(decimal)] = EdmCoreModel.Instance.GetDecimal(isNullable: false);
				dictionary[typeof(byte[])] = EdmCoreModel.Instance.GetBinary(isNullable: true);
				dictionary[typeof(char)] = EdmCoreModel.Instance.GetString(isNullable: false);
				dictionary[typeof(string)] = EdmCoreModel.Instance.GetString(isNullable: true);
				dictionary[typeof(Uri)] = EdmCoreModel.Instance.GetString(isNullable: true);
				dictionary[typeof(Stream)] = EdmCoreModel.Instance.GetStream(isNullable: true);
				s_EdmPrimitiveTypeReferenceMap = dictionary;
			}
			return dictionary;
		}
	}

	private static Dictionary<Type, IEdmPrimitiveTypeReference> NullableEdmPrimitiveTypeReferenceMap
	{
		get
		{
			Dictionary<Type, IEdmPrimitiveTypeReference> dictionary = s_NullableEdmPrimitiveTypeReferenceMap;
			if (dictionary == null)
			{
				dictionary = new Dictionary<Type, IEdmPrimitiveTypeReference>();
				dictionary[typeof(bool?)] = EdmCoreModel.Instance.GetBoolean(isNullable: true);
				dictionary[typeof(byte?)] = EdmCoreModel.Instance.GetByte(isNullable: true);
				dictionary[typeof(sbyte?)] = EdmCoreModel.Instance.GetSByte(isNullable: true);
				dictionary[typeof(short?)] = EdmCoreModel.Instance.GetInt16(isNullable: true);
				dictionary[typeof(ushort?)] = EdmCoreModel.Instance.GetInt32(isNullable: true);
				dictionary[typeof(int?)] = EdmCoreModel.Instance.GetInt32(isNullable: true);
				dictionary[typeof(uint?)] = EdmCoreModel.Instance.GetInt64(isNullable: true);
				dictionary[typeof(long?)] = EdmCoreModel.Instance.GetInt64(isNullable: true);
				dictionary[typeof(ulong?)] = EdmCoreModel.Instance.GetInt64(isNullable: true);
				dictionary[typeof(float?)] = EdmCoreModel.Instance.GetSingle(isNullable: true);
				dictionary[typeof(double?)] = EdmCoreModel.Instance.GetDouble(isNullable: true);
				dictionary[typeof(DateTime?)] = EdmCoreModel.Instance.GetPrimitive(EdmPrimitiveTypeKind.DateTime, isNullable: true);
				dictionary[typeof(TimeSpan?)] = EdmCoreModel.Instance.GetPrimitive(EdmPrimitiveTypeKind.Time, isNullable: true);
				dictionary[typeof(Guid?)] = EdmCoreModel.Instance.GetGuid(isNullable: true);
				dictionary[typeof(decimal?)] = EdmCoreModel.Instance.GetDecimal(isNullable: true);
				dictionary[typeof(char?)] = EdmCoreModel.Instance.GetString(isNullable: true);
				s_NullableEdmPrimitiveTypeReferenceMap = dictionary;
			}
			return dictionary;
		}
	}

	private static Dictionary<string, Type> EdmPrimitiveTypeNameToTypeMap
	{
		get
		{
			Dictionary<string, Type> dictionary = s_EdmPrimitiveTypeNameToTypeMap;
			if (dictionary == null)
			{
				dictionary = new Dictionary<string, Type>();
				foreach (KeyValuePair<Type, IEdmPrimitiveTypeReference> item in EdmPrimitiveTypeReferenceMap)
				{
					if (item.Key != typeof(Uri))
					{
						dictionary[item.Value.FullName()] = item.Key;
					}
				}
				s_EdmPrimitiveTypeNameToTypeMap = dictionary;
			}
			return dictionary;
		}
	}

	private static Dictionary<string, IEdmPrimitiveTypeReference> EdmPrimitiveTypeNameToTypeReferenceMap
	{
		get
		{
			Dictionary<string, IEdmPrimitiveTypeReference> dictionary = s_EdmPrimitiveTypeNameToTypeReferenceMap;
			if (dictionary == null)
			{
				dictionary = new Dictionary<string, IEdmPrimitiveTypeReference>();
				foreach (KeyValuePair<Type, IEdmPrimitiveTypeReference> item in EdmPrimitiveTypeReferenceMap)
				{
					dictionary[item.Value.FullName()] = item.Value;
				}
				s_EdmPrimitiveTypeNameToTypeReferenceMap = dictionary;
			}
			return dictionary;
		}
	}

	internal static IEdmPrimitiveTypeReference GetEdmPrimitiveTypeReference(Type type)
	{
		if (TryGetEdmPrimitiveTypeReference(type, out var primitiveTypeReference))
		{
			return primitiveTypeReference;
		}
		throw new ArgumentException("Cannot find type");
	}

	internal static bool TryGetEdmPrimitiveTypeReference(Type type, out IEdmPrimitiveTypeReference primitiveTypeReference)
	{
		if (type.IsEnum)
		{
			type = type.GetEnumUnderlyingType();
		}
		if (EdmPrimitiveTypeReferenceMap.TryGetValue(type, out primitiveTypeReference))
		{
			return true;
		}
		if (NullableEdmPrimitiveTypeReferenceMap.TryGetValue(type, out primitiveTypeReference))
		{
			return true;
		}
		primitiveTypeReference = null;
		return false;
	}

	internal static bool TryGetEdmPrimitiveTypeReference(string typeName, out IEdmPrimitiveTypeReference primitiveTypeReference)
	{
		if (EdmPrimitiveTypeNameToTypeReferenceMap.TryGetValue(typeName, out primitiveTypeReference))
		{
			return true;
		}
		primitiveTypeReference = null;
		return false;
	}

	internal static bool TryGetTypeFromEdmPrimitiveTypeName(string typeName, out Type type)
	{
		return EdmPrimitiveTypeNameToTypeMap.TryGetValue(typeName, out type);
	}
}
