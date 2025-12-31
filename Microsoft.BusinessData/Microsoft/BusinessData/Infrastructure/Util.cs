using System;
using System.Collections.Generic;
using System.Reflection;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Infrastructure;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
public static class Util
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>Returns <see cref="T:System.Collections.Generic.IList`1" />.</returns>
	/// <param name="delimiter"></param>
	/// <param name="str"></param>
	public static IList<string> Split(char delimiter, string str)
	{
		if (string.IsNullOrEmpty(str))
		{
			throw new ArgumentNullException("str");
		}
		IList<string> list = new List<string>(5);
		int num = 0;
		int length = str.Length;
		for (int i = 0; i < length; i++)
		{
			if (str[i] == delimiter && i < length - 1 && str[i + 1] == delimiter)
			{
				i++;
			}
			else if (str[i] == delimiter)
			{
				if (i - num > 0)
				{
					list.Add(str.Substring(num, i - num));
				}
				i++;
				num = i;
			}
		}
		if (num < length)
		{
			list.Add(str.Substring(num));
		}
		return list;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>Returns <see cref="T:System.Reflection.MemberInfo" />.</returns>
	/// <param name="type"></param>
	/// <param name="fieldOrPropertyName"></param>
	/// <param name="bindingFlags"></param>
	public static MemberInfo ProbeType(Type type, string fieldOrPropertyName, BindingFlags value)
	{
		if (type == null)
		{
			throw new ArgumentNullException("type");
		}
		MemberInfo memberInfo = null;
		memberInfo = type.GetField(fieldOrPropertyName, value);
		if (memberInfo == null)
		{
			memberInfo = type.GetProperty(fieldOrPropertyName, value);
		}
		return memberInfo;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>Returns <see cref="T:System.Object" />.</returns>
	/// <param name="fieldOrProperty"></param>
	/// <param name="instance"></param>
	/// <param name="parentTypeForFieldOrProperty"></param>
	[CLSCompliant(false)]
	public static object GetReflectedValue(MemberInfo fieldOrProperty, object instance, ITypeDescriptor parentTypeForFieldOrProperty)
	{
		FieldInfo fieldInfo = fieldOrProperty as FieldInfo;
		if (fieldInfo != null)
		{
			return fieldInfo.GetValue(instance);
		}
		PropertyInfo propertyInfo = fieldOrProperty as PropertyInfo;
		if (propertyInfo != null)
		{
			try
			{
				return propertyInfo.GetValue(instance, null);
			}
			catch (TargetParameterCountException)
			{
				throw new InvalidMetadataObjectException();
			}
		}
		throw new InvalidMetadataObjectException();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="fieldOrProperty"></param>
	/// <param name="instance"></param>
	/// <param name="parentTypeForFieldOrProperty"></param>
	/// <param name="value"></param>
	[CLSCompliant(false)]
	public static void SetReflectedValue(MemberInfo fieldOrProperty, object instance, ITypeDescriptor parentTypeForFieldOrProperty, object value)
	{
		FieldInfo fieldInfo = fieldOrProperty as FieldInfo;
		if (fieldInfo != null)
		{
			fieldInfo.SetValue(instance, value);
			return;
		}
		PropertyInfo propertyInfo = fieldOrProperty as PropertyInfo;
		if (propertyInfo != null)
		{
			propertyInfo.SetValue(instance, value, null);
			return;
		}
		throw new InvalidMetadataObjectException();
	}

	public static string EscapeDotNotationPath(string unescaped)
	{
		if (unescaped == null)
		{
			throw new ArgumentNullException("unescaped");
		}
		string text = unescaped.Replace("\\", "\\\\");
		text = text.Replace(".", "\\.");
		return text.Replace("[", "\\[");
	}

	public static string Escape(char valueToEscape, string unescapedStr)
	{
		if (unescapedStr == null)
		{
			throw new ArgumentNullException("unescapedStr");
		}
		string oldValue = new string(valueToEscape, 1);
		string newValue = new string(valueToEscape, 2);
		return unescapedStr.Replace(oldValue, newValue);
	}

	public static string Unescape(char valueToUnescape, string escapedStr)
	{
		if (escapedStr == null)
		{
			throw new ArgumentNullException("escapedStr");
		}
		string oldValue = new string(valueToUnescape, 2);
		string newValue = new string(valueToUnescape, 1);
		return escapedStr.Replace(oldValue, newValue);
	}
}
