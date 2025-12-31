using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using Microsoft.Exchange.WebServices.Data;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.Discovery.Internal;

internal sealed class ExchangeQueryMapper
{
	private static object initializationLock = new object();

	private static Dictionary<string, PropertyDefinitionBase> propertyMappings = null;

	internal static Dictionary<string, PropertyDefinitionBase> PropertyMappings
	{
		get
		{
			if (propertyMappings == null)
			{
				lock (initializationLock)
				{
					if (propertyMappings == null)
					{
						propertyMappings = new Dictionary<string, PropertyDefinitionBase>();
						AddPropertyMappingsForType(typeof(ItemSchema), propertyMappings);
						AddPropertyMappingsForType(typeof(EmailMessageSchema), propertyMappings);
					}
				}
			}
			return propertyMappings;
		}
	}

	internal static Dictionary<string, PropertyDefinitionBase> GetPropertyDefinitionsFromType(Type type)
	{
		Dictionary<string, PropertyDefinitionBase> dictionary = new Dictionary<string, PropertyDefinitionBase>();
		IEnumerable<FieldInfo> enumerable = from field in type.GetFields()
			select (field);
		foreach (FieldInfo item in enumerable)
		{
			if (!dictionary.ContainsKey(item.Name.ToUpperInvariant()))
			{
				object value = item.GetValue(null);
				PropertyDefinitionBase val = (PropertyDefinitionBase)((value is PropertyDefinitionBase) ? value : null);
				if (val != null)
				{
					dictionary.Add(item.Name.ToUpperInvariant(), val);
				}
			}
		}
		return dictionary;
	}

	internal static void AddPropertyMappingsForType(Type type, Dictionary<string, PropertyDefinitionBase> propertyMappings)
	{
		Dictionary<string, PropertyDefinitionBase> propertyDefinitionsFromType = GetPropertyDefinitionsFromType(type);
		foreach (KeyValuePair<string, PropertyDefinitionBase> item in propertyDefinitionsFromType)
		{
			if (!propertyMappings.ContainsKey(item.Key))
			{
				propertyMappings.Add(item.Key, item.Value);
			}
		}
	}

	internal static ItemView GetView(int rowLimit, string[] selectProperties)
	{
		//IL_000f: Unknown result type (might be due to invalid IL or missing references)
		//IL_0015: Expected O, but got Unknown
		if (selectProperties == null)
		{
			throw new ArgumentNullException("selectProperties");
		}
		ItemView val = new ItemView(rowLimit);
		((ViewBase)val).PropertySet = GetPropertySet(selectProperties);
		ULS.SendTraceTag(4023553u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Verbose, "SelectProperties: {0}", selectProperties);
		return val;
	}

	internal static PropertySet GetPropertySet(string[] selectProperties)
	{
		//IL_0019: Unknown result type (might be due to invalid IL or missing references)
		//IL_001f: Expected O, but got Unknown
		if (selectProperties == null)
		{
			throw new ArgumentNullException("selectProperties");
		}
		if (selectProperties.Length == 0)
		{
			return PropertySet.FirstClassProperties;
		}
		PropertySet val = new PropertySet();
		foreach (string text in selectProperties)
		{
			string key = text.Trim().ToUpperInvariant();
			if (PropertyMappings.ContainsKey(key))
			{
				val.Add(PropertyMappings[key]);
			}
		}
		return val;
	}

	internal static bool OwaIdRequested(string[] selectProperties)
	{
		if (selectProperties == null)
		{
			throw new ArgumentNullException("selectProperties");
		}
		foreach (string text in selectProperties)
		{
			string text2 = text.Trim();
			if (text2.Equals("OwaId", StringComparison.OrdinalIgnoreCase))
			{
				return true;
			}
		}
		return false;
	}
}
