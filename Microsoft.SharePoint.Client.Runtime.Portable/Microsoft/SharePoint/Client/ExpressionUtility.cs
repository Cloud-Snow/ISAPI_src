using System;
using System.Collections.Generic;
using System.Linq.Expressions;
using System.Reflection;

namespace Microsoft.SharePoint.Client;

internal static class ExpressionUtility
{
	public static Expression StripQuotes(Expression exp)
	{
		while (exp != null && exp.NodeType == ExpressionType.Quote)
		{
			exp = ((UnaryExpression)exp).Operand;
		}
		return exp;
	}

	public static Expression StripConverts(Expression exp)
	{
		while (exp != null && exp.NodeType == ExpressionType.Convert)
		{
			exp = ((UnaryExpression)exp).Operand;
		}
		return exp;
	}

	public static bool IsGetFieldValueMethod(MethodInfo method)
	{
		PseudoRemoteAttribute pseudoRemoteAttribute = (PseudoRemoteAttribute)method.GetCustomAttribute(typeof(PseudoRemoteAttribute));
		if (pseudoRemoteAttribute != null && pseudoRemoteAttribute.Name == "GetFieldValue")
		{
			return true;
		}
		return false;
	}

	internal static Type GetElementType(Type seqType)
	{
		Type type = FindIEnumerable(seqType);
		if ((object)type == null)
		{
			return null;
		}
		return type.GenericTypeArguments[0];
	}

	private static Type FindIEnumerable(Type seqType)
	{
		if ((object)seqType == null || (object)seqType == typeof(string))
		{
			return null;
		}
		if (seqType.IsArray)
		{
			return typeof(IEnumerable<>).MakeGenericType(seqType.GetElementType());
		}
		TypeInfo typeInfo = seqType.GetTypeInfo();
		if (typeInfo.IsGenericType)
		{
			Type[] genericTypeArguments = seqType.GenericTypeArguments;
			foreach (Type type in genericTypeArguments)
			{
				Type type2 = typeof(IEnumerable<>).MakeGenericType(type);
				if (ClientUtility.IsAssignableFrom(type2, seqType))
				{
					return type2;
				}
			}
		}
		IEnumerable<Type> implementedInterfaces = typeInfo.ImplementedInterfaces;
		if (implementedInterfaces != null)
		{
			foreach (Type item in implementedInterfaces)
			{
				Type type3 = FindIEnumerable(item);
				if ((object)type3 != null)
				{
					return type3;
				}
			}
		}
		if ((object)typeInfo.BaseType != null && (object)typeInfo.BaseType != typeof(object))
		{
			return FindIEnumerable(typeInfo.BaseType);
		}
		return null;
	}
}
