using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.OData;

internal static class ODataMethodPropertyParser
{
	internal static string GetODataEntityUrl(IMethod method)
	{
		string empty = string.Empty;
		INamedPropertyDictionary properties = method.GetProperties();
		if (properties.ContainsKey("ODataEntityUrl"))
		{
			empty = (string)properties["ODataEntityUrl"];
			if (string.IsNullOrWhiteSpace(empty))
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataSystemUtility_cs8"), new object[3] { empty, "ODataEntityUrl", method.Name }));
			}
			return empty;
		}
		throw new MissingMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataSystemUtility_cs7"), new object[2] { "ODataEntityUrl", method.Name }));
	}

	internal static string GetHttpMethod(IMethod method, string[] allowedMethods, string defaultMethod = null)
	{
		string httpMethod = null;
		INamedPropertyDictionary properties = method.GetProperties();
		if (properties.ContainsKey("ODataHttpMethod"))
		{
			httpMethod = (string)properties["ODataHttpMethod"];
			httpMethod = httpMethod.ToUpper(CultureInfo.InvariantCulture);
			List<string> list = new List<string>(allowedMethods);
			int num = list.FindIndex((string s) => string.Compare(httpMethod, s, StringComparison.OrdinalIgnoreCase) == 0);
			if (num == -1)
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataSystemUtility_cs8"), new object[3] { httpMethod, "ODataHttpMethod", method.Name }));
			}
		}
		else
		{
			if (string.IsNullOrEmpty(defaultMethod))
			{
				throw new MissingMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataSystemUtility_cs7"), new object[2] { "ODataHttpMethod", method.Name }));
			}
			httpMethod = defaultMethod;
		}
		return httpMethod;
	}

	internal static string GetODataFormat(IMethod method)
	{
		string text = null;
		INamedPropertyDictionary properties = method.GetProperties();
		if (properties.ContainsKey("ODataFormat"))
		{
			text = (string)properties["ODataFormat"];
			if (string.IsNullOrEmpty(text))
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataSystemUtility_cs8"), new object[3] { text, "ODataFormat", method.Name }));
			}
		}
		return text;
	}

	internal static bool IsODataServiceOperation(IMethod method)
	{
		INamedPropertyDictionary properties = method.GetProperties();
		return ODataSystemPropertyParser.GetBoolean(properties, "ODataServiceOperation", defaultValue: true);
	}

	internal static PayloadKind GetPayloadKind(IMethod method, PayloadKind defaultKind, string[] allowedKind)
	{
		PayloadKind result = defaultKind;
		INamedPropertyDictionary properties = method.GetProperties();
		if (properties.ContainsKey("ODataPayloadKind"))
		{
			string payload = (string)properties["ODataPayloadKind"];
			List<string> list = new List<string>(allowedKind);
			int num = list.FindIndex((string s) => string.Compare(payload, s, StringComparison.OrdinalIgnoreCase) == 0);
			if (num == -1)
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataSystemUtility_cs8"), new object[3] { payload, "ODataPayloadKind", method.Name }));
			}
			result = (PayloadKind)System.ComponentModel.TypeDescriptor.GetConverter(typeof(PayloadKind)).ConvertFrom(payload);
		}
		return result;
	}

	internal static string GetODataEntityType(ITypeDescriptor typeDescr)
	{
		return GetODataStringPropertyValue(typeDescr, "ODataEntityType");
	}

	internal static string GetODataItemNavigationLink(ITypeDescriptor typeDescr, bool throwIfNotExist = false)
	{
		return GetODataStringPropertyValue(typeDescr, "ODataNavigation", throwIfNotExist);
	}

	private static string GetODataStringPropertyValue(ITypeDescriptor typeDescr, string propName, bool throwIfNotExist = false)
	{
		INamedPropertyDictionary properties = typeDescr.GetProperties();
		string text = string.Empty;
		if (properties.ContainsKey(propName))
		{
			text = properties[propName] as string;
		}
		if (throwIfNotExist && string.IsNullOrWhiteSpace(text))
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataSystemPropertyParser_cs6"), new object[2] { propName, typeDescr.Name }));
		}
		return text;
	}
}
