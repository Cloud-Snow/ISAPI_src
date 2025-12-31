using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.Data.OData;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.OData;

internal static class ODataWriterEx
{
	internal static void Write(ODataWriter odataWriter, ODataEntryEx entryEx)
	{
		if (odataWriter == null)
		{
			throw new ArgumentNullException("odataWriter");
		}
		if (entryEx == null)
		{
			throw new ArgumentNullException("entryEx");
		}
		WriteODataItemEx(odataWriter, entryEx);
		odataWriter.Flush();
	}

	internal static ODataEntryEx GetODataEntryEx(IEnumerable<ParameterInputValue> inputValues)
	{
		if (inputValues == null)
		{
			throw new ArgumentNullException("inputValues");
		}
		ODataEntryEx oDataEntryEx = new ODataEntryEx(new ODataEntry());
		List<ODataProperty> list = new List<ODataProperty>();
		foreach (ParameterInputValue inputValue in inputValues)
		{
			if (inputValue.Value != null)
			{
				IParameter parameter = inputValue.Parameter;
				ITypeDescriptor rootTypeDescriptor = parameter.GetRootTypeDescriptor();
				string oDataEntityType = ODataMethodPropertyParser.GetODataEntityType(rootTypeDescriptor);
				if (string.IsNullOrWhiteSpace(oDataEntityType))
				{
					list.Add(GetODataEntryPropery(parameter, rootTypeDescriptor, inputValue.Value));
					continue;
				}
				string oDataItemNavigationLink = ODataMethodPropertyParser.GetODataItemNavigationLink(rootTypeDescriptor, throwIfNotExist: true);
				oDataEntryEx.AddChildItem(GetODataItemEx(parameter, rootTypeDescriptor, inputValue.Value, 1, oDataItemNavigationLink));
			}
		}
		oDataEntryEx.Entry.Properties = list;
		return oDataEntryEx;
	}

	private static void WriteODataItemEx(ODataWriter writer, ODataItemEx itemEx)
	{
		if (itemEx.NavigationLink != null)
		{
			writer.WriteStart(itemEx.NavigationLink);
		}
		switch (itemEx.Kind)
		{
		case PayloadKind.Entry:
			writer.WriteStart((itemEx as ODataEntryEx).Entry);
			break;
		case PayloadKind.Feed:
			writer.WriteStart((itemEx as ODataFeedEx).Feed);
			break;
		}
		foreach (ODataItemEx childItem in itemEx.ChildItems)
		{
			WriteODataItemEx(writer, childItem);
		}
		writer.WriteEnd();
		if (itemEx.NavigationLink != null)
		{
			writer.WriteEnd();
		}
	}

	private static ODataItemEx GetODataItemEx(IParameter parameter, ITypeDescriptor paramTypeDescr, object value, int expansionDepth, string navigationLinkName = null)
	{
		if (expansionDepth > 1)
		{
			throw new RuntimeException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_ODataSystemUtility_RequestUnsupportedDepth"), new object[1] { 2 }));
		}
		ODataItemEx oDataItemEx = null;
		Type dotNetType = parameter.TypeReflector.GetDotNetType(paramTypeDescr);
		if (dotNetType.IsAssignableFrom(typeof(DynamicType[])))
		{
			ODataFeed oDataFeed = new ODataFeed();
			oDataFeed.Id = "Feed";
			oDataItemEx = new ODataFeedEx(oDataFeed);
			if (!string.IsNullOrEmpty(navigationLinkName))
			{
				oDataItemEx.NavigationLink = new ODataNavigationLink
				{
					IsCollection = true,
					Name = navigationLinkName,
					Url = new Uri("urn:")
				};
			}
			DynamicType[] array = (DynamicType[])value;
			DynamicType[] array2 = array;
			foreach (DynamicType value2 in array2)
			{
				oDataItemEx.AddChildItem(GetODataItemEx(parameter, paramTypeDescr.GetChildTypeDescriptors()[0], value2, expansionDepth));
			}
		}
		else
		{
			if (!dotNetType.IsAssignableFrom(typeof(DynamicType)))
			{
				throw new InvalidOperationException("OData only supports arry of DynamicType or DynamicType object for OData feeds or entries.");
			}
			ODataEntry oDataEntry = new ODataEntry();
			oDataEntry.Id = "Entry";
			oDataItemEx = new ODataEntryEx(oDataEntry);
			if (!string.IsNullOrEmpty(navigationLinkName))
			{
				oDataItemEx.NavigationLink = new ODataNavigationLink
				{
					IsCollection = false,
					Name = navigationLinkName,
					Url = new Uri("urn:")
				};
			}
			List<ODataProperty> list = new List<ODataProperty>();
			DynamicType dynamicType = (DynamicType)value;
			ITypeDescriptorCollection childTypeDescriptors = paramTypeDescr.GetChildTypeDescriptors();
			foreach (ITypeDescriptor item in childTypeDescriptors)
			{
				string key = ((!string.IsNullOrEmpty(item.LobName)) ? item.LobName : item.Name);
				if (dynamicType.ContainsKey(key) && dynamicType[item.Name] != null)
				{
					string oDataEntityType = ODataMethodPropertyParser.GetODataEntityType(item);
					if (string.IsNullOrEmpty(oDataEntityType))
					{
						list.Add(GetODataEntryPropery(parameter, item, dynamicType[item.Name]));
						continue;
					}
					string oDataItemNavigationLink = ODataMethodPropertyParser.GetODataItemNavigationLink(item, throwIfNotExist: true);
					oDataItemEx.AddChildItem(GetODataItemEx(parameter, item, dynamicType[item.Name], expansionDepth + 1, oDataItemNavigationLink));
				}
			}
			ODataEntry entry = (oDataItemEx as ODataEntryEx).Entry;
			entry.Properties = list;
		}
		return oDataItemEx;
	}

	private static ODataProperty GetODataEntryPropery(IParameter parameter, ITypeDescriptor paramTypeDescr, object value)
	{
		Type dotNetType = parameter.TypeReflector.GetDotNetType(paramTypeDescr);
		string name = ((!string.IsNullOrEmpty(paramTypeDescr.LobName)) ? paramTypeDescr.LobName : paramTypeDescr.Name);
		if (dotNetType.IsAssignableFrom(typeof(DynamicType[])))
		{
			throw new InvalidOperationException("OData does not support array of complex types in the input.");
		}
		if (dotNetType.IsAssignableFrom(typeof(DynamicType)))
		{
			ODataProperty oDataProperty = new ODataProperty();
			oDataProperty.Name = name;
			oDataProperty.Value = CreateComplexValue(parameter, paramTypeDescr, value as DynamicType);
			return oDataProperty;
		}
		ODataProperty oDataProperty2 = new ODataProperty();
		oDataProperty2.Name = name;
		oDataProperty2.Value = value;
		return oDataProperty2;
	}

	private static ODataComplexValue CreateComplexValue(IParameter parameter, ITypeDescriptor td, DynamicType inputObject)
	{
		ODataComplexValue oDataComplexValue = null;
		ITypeDescriptorCollection childTypeDescriptors = td.GetChildTypeDescriptors();
		List<ODataProperty> list = new List<ODataProperty>();
		foreach (ITypeDescriptor item in childTypeDescriptors)
		{
			string name = ((!string.IsNullOrEmpty(item.LobName)) ? item.LobName : item.Name);
			if (inputObject.ContainsKey(item.Name))
			{
				Type dotNetType = parameter.TypeReflector.GetDotNetType(item);
				ODataProperty oDataProperty = null;
				if (dotNetType.IsAssignableFrom(typeof(DynamicType[])))
				{
					throw new InvalidOperationException("OData does not support array of complex types in the input.");
				}
				if (dotNetType.IsAssignableFrom(typeof(DynamicType)))
				{
					ODataProperty oDataProperty2 = new ODataProperty();
					oDataProperty2.Name = name;
					oDataProperty2.Value = CreateComplexValue(parameter, item, inputObject[item.Name] as DynamicType);
					oDataProperty = oDataProperty2;
				}
				else
				{
					ODataProperty oDataProperty3 = new ODataProperty();
					oDataProperty3.Name = name;
					oDataProperty3.Value = inputObject[item.Name];
					oDataProperty = oDataProperty3;
				}
				list.Add(oDataProperty);
			}
		}
		if (list.Count > 0)
		{
			oDataComplexValue = new ODataComplexValue();
			oDataComplexValue.Properties = list;
		}
		return oDataComplexValue;
	}
}
