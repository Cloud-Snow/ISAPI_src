using System;
using System.Collections.Generic;
using System.Globalization;
using System.Net;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.Data.Edm;
using Microsoft.Data.Edm.Library;
using Microsoft.Data.OData;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.OData;

internal static class ODataLibHelper
{
	public static IBCSODataRequest CreateODataRequest(string odataUrl, string method, ICredentials credentials, IEnumerable<X509Certificate2> certificates, IWebProxy proxy, int timeout, IDictionary<string, string> requestHeaders, string connectionGroup, ODataOperation operation)
	{
		if (string.IsNullOrEmpty(odataUrl))
		{
			throw new ArgumentNullException("odataUrl");
		}
		if (string.IsNullOrEmpty(method))
		{
			throw new ArgumentNullException("method");
		}
		ODataHttpClientRequestMessage oDataHttpClientRequestMessage = new ODataHttpClientRequestMessage(odataUrl, operation);
		oDataHttpClientRequestMessage.Method = method;
		if (requestHeaders != null)
		{
			foreach (string key in requestHeaders.Keys)
			{
				oDataHttpClientRequestMessage.SetHeader(key, requestHeaders[key]);
			}
		}
		if (proxy != null)
		{
			oDataHttpClientRequestMessage.Proxy = proxy;
		}
		oDataHttpClientRequestMessage.Credentials = credentials;
		if (timeout > 0)
		{
			oDataHttpClientRequestMessage.Timeout = timeout;
		}
		if (certificates != null)
		{
			foreach (X509Certificate2 certificate in certificates)
			{
				oDataHttpClientRequestMessage.AddCertificate(certificate);
			}
		}
		if (!string.IsNullOrEmpty(connectionGroup))
		{
			oDataHttpClientRequestMessage.ConnectionGroupName = connectionGroup;
		}
		oDataHttpClientRequestMessage.SetHeader("User-Agent", "Microsoft.Sharepoint");
		return oDataHttpClientRequestMessage;
	}

	public static void WriteRequestMessage(IODataRequestMessage odataRequestMessage, string version, Uri baseUri, string mimeType, IList<ParameterInputValue> inputValues)
	{
		ODataVersion oDataVersion = GetODataVersion(version);
		ODataMessageWriterSettings oDataMessageWriterSettings = new ODataMessageWriterSettings();
		oDataMessageWriterSettings.BaseUri = baseUri;
		oDataMessageWriterSettings.Version = oDataVersion;
		ODataMessageWriterSettings oDataMessageWriterSettings2 = oDataMessageWriterSettings;
		ODataFormat oDataFormatKind = GetODataFormatKind(mimeType);
		oDataMessageWriterSettings2.SetContentType(oDataFormatKind);
		using (ODataMessageWriter oDataMessageWriter = new ODataMessageWriter(odataRequestMessage, oDataMessageWriterSettings2))
		{
			ODataWriter odataWriter = oDataMessageWriter.CreateODataEntryWriter();
			ODataWriterEx.Write(odataWriter, ODataWriterEx.GetODataEntryEx(inputValues));
		}
		if (oDataFormatKind == ODataFormat.VerboseJson)
		{
			odataRequestMessage.SetHeader("Content-Type", "application/json");
		}
	}

	public static string ReadErrorMessage(IBCSODataResponse odataResponseMsg)
	{
		string text = null;
		using ODataMessageReader oDataMessageReader = new ODataMessageReader(odataResponseMsg);
		return oDataMessageReader.ReadError()?.Message;
	}

	public static List<DynamicType> ReadFeed(IBCSODataResponse odataResponseMsg, IParameter returnParameter, IEdmModel odataMetadata, out Uri nextPageLink)
	{
		List<DynamicType> list = null;
		nextPageLink = null;
		ODataMessageReaderSettings oDataMessageReaderSettings = new ODataMessageReaderSettings();
		oDataMessageReaderSettings.CheckCharacters = true;
		oDataMessageReaderSettings.DisablePrimitiveTypeConversion = false;
		if (oDataMessageReaderSettings.MessageQuotas != null)
		{
			oDataMessageReaderSettings.MessageQuotas.MaxReceivedMessageSize = long.MaxValue;
		}
		try
		{
			using ODataMessageReader messageReader = new ODataMessageReader(odataResponseMsg, oDataMessageReaderSettings, odataMetadata);
			ITypeDescriptor rootTypeDescriptor = returnParameter.GetRootTypeDescriptor();
			ODataReader reader = CreateODataFeedReader(odataMetadata, rootTypeDescriptor, messageReader);
			ODataFeedEx oDataFeedEx = ODataReaderEx.GetODataItemEx(reader) as ODataFeedEx;
			ITypeDescriptorCollection childDescriptors = GetChildDescriptors(rootTypeDescriptor);
			nextPageLink = oDataFeedEx.Feed.NextPageLink;
			return ReadODataFeedProperties(oDataFeedEx, childDescriptors, returnParameter);
		}
		catch (ODataException ex)
		{
			ULS.SendTraceTag(2220169u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex.ToString());
			throw new RuntimeException(Resources.ResourceManager.GetString("ApplicationRegistry_ODataFeedError"), ex);
		}
	}

	public static DynamicType ReadODataEntry(IODataResponseMessage odataResponseMsg, IParameter returnParameter, IEdmModel odataMetadata)
	{
		return ReadODataEntry(odataResponseMsg, returnParameter, odataMetadata, convertToBdcTypes: false);
	}

	public static DynamicType ReadODataEntry(IODataResponseMessage odataResponseMsg, IParameter returnParameter, IEdmModel odataMetadata, bool convertToBdcTypes)
	{
		DynamicType dynamicType = null;
		ODataMessageReaderSettings oDataMessageReaderSettings = new ODataMessageReaderSettings();
		oDataMessageReaderSettings.CheckCharacters = true;
		oDataMessageReaderSettings.DisablePrimitiveTypeConversion = false;
		if (oDataMessageReaderSettings.MessageQuotas != null)
		{
			oDataMessageReaderSettings.MessageQuotas.MaxReceivedMessageSize = long.MaxValue;
		}
		using ODataMessageReader messageReader = CreateODataMessageReader(odataResponseMsg, oDataMessageReaderSettings, odataMetadata);
		ITypeDescriptor rootTypeDescriptor = returnParameter.GetRootTypeDescriptor();
		ODataReader reader = CreateODataEntryReader(odataMetadata, rootTypeDescriptor, messageReader);
		ODataEntryEx entry = ODataReaderEx.GetODataItemEx(reader) as ODataEntryEx;
		ITypeDescriptorCollection childDescriptors = GetChildDescriptors(rootTypeDescriptor);
		return ReadODataEntryProperties(entry, childDescriptors, returnParameter, convertToBdcTypes);
	}

	public static object ReadODataCollection(IBCSODataResponse odataResponse, IParameter returnParameter, IEdmModel odataMetadata)
	{
		ITypeDescriptor rootTypeDescriptor = returnParameter.GetRootTypeDescriptor();
		ODataMessageReaderSettings oDataMessageReaderSettings = new ODataMessageReaderSettings();
		oDataMessageReaderSettings.CheckCharacters = true;
		oDataMessageReaderSettings.DisablePrimitiveTypeConversion = false;
		if (oDataMessageReaderSettings.MessageQuotas != null)
		{
			oDataMessageReaderSettings.MessageQuotas.MaxReceivedMessageSize = long.MaxValue;
		}
		List<DynamicType> list = new List<DynamicType>();
		using (ODataMessageReader messageReader = new ODataMessageReader(odataResponse, oDataMessageReaderSettings, odataMetadata))
		{
			ODataCollectionReader oDataCollectionReader = CreateODataCollectionReader(odataMetadata, rootTypeDescriptor, messageReader);
			while (oDataCollectionReader.Read())
			{
				switch (oDataCollectionReader.State)
				{
				case ODataCollectionReaderState.Value:
					if (oDataCollectionReader.Item is ODataComplexValue oDataComplexValue)
					{
						ITypeDescriptorCollection childDescriptors = GetChildDescriptors(rootTypeDescriptor);
						DynamicType item = ReadODataProperties(returnParameter, childDescriptors, oDataComplexValue.Properties);
						list.Add(item);
					}
					break;
				}
			}
		}
		object result = null;
		Type dotNetType = returnParameter.TypeReflector.GetDotNetType(rootTypeDescriptor);
		if (dotNetType.IsAssignableFrom(typeof(DynamicType[])))
		{
			result = list.ToArray();
		}
		else if (dotNetType.IsAssignableFrom(typeof(DynamicType)) && list.Count > 0)
		{
			result = list[0];
		}
		return result;
	}

	public static object ReadODataProperty(IBCSODataResponse odataResponseMsg, IParameter returnParameter, IEdmModel odataMetadata)
	{
		object result = null;
		ITypeDescriptor rootTypeDescriptor = returnParameter.GetRootTypeDescriptor();
		if (string.IsNullOrEmpty(rootTypeDescriptor.LobName))
		{
			_ = rootTypeDescriptor.Name;
		}
		else
		{
			_ = rootTypeDescriptor.LobName;
		}
		ODataMessageReaderSettings oDataMessageReaderSettings = new ODataMessageReaderSettings();
		oDataMessageReaderSettings.CheckCharacters = true;
		oDataMessageReaderSettings.DisablePrimitiveTypeConversion = false;
		if (oDataMessageReaderSettings.MessageQuotas != null)
		{
			oDataMessageReaderSettings.MessageQuotas.MaxReceivedMessageSize = long.MaxValue;
		}
		using (ODataMessageReader messageReader = new ODataMessageReader(odataResponseMsg, oDataMessageReaderSettings, odataMetadata))
		{
			ODataProperty oDataProperty = ReadProperty(odataMetadata, rootTypeDescriptor, messageReader);
			if (oDataProperty != null && oDataProperty.Value is ODataComplexValue)
			{
				returnParameter.TypeReflector.GetDotNetType(rootTypeDescriptor);
				ODataComplexValue oDataComplexValue = (ODataComplexValue)oDataProperty.Value;
				ITypeDescriptorCollection childDescriptors = GetChildDescriptors(rootTypeDescriptor);
				DynamicType dynamicType = ReadODataProperties(returnParameter, childDescriptors, oDataComplexValue.Properties);
				result = dynamicType;
			}
			else
			{
				result = oDataProperty?.Value;
			}
		}
		return result;
	}

	public static object ReadODataValue(IBCSODataResponse odataResponseMsg, IEdmModel odataMetadata)
	{
		object obj = null;
		ODataMessageReaderSettings oDataMessageReaderSettings = new ODataMessageReaderSettings();
		oDataMessageReaderSettings.CheckCharacters = true;
		oDataMessageReaderSettings.DisablePrimitiveTypeConversion = false;
		if (oDataMessageReaderSettings.MessageQuotas != null)
		{
			oDataMessageReaderSettings.MessageQuotas.MaxReceivedMessageSize = long.MaxValue;
		}
		using ODataMessageReader oDataMessageReader = new ODataMessageReader(odataResponseMsg, oDataMessageReaderSettings, odataMetadata);
		return oDataMessageReader.ReadValue(null);
	}

	public static Uri ReadODataStreamUri(IBCSODataResponse odataResponseMsg, IParameter parameterWithDirectionReturn, IEdmModel odataMetadata)
	{
		Uri result = null;
		ODataMessageReaderSettings oDataMessageReaderSettings = new ODataMessageReaderSettings();
		oDataMessageReaderSettings.CheckCharacters = true;
		oDataMessageReaderSettings.DisablePrimitiveTypeConversion = false;
		if (oDataMessageReaderSettings.MessageQuotas != null)
		{
			oDataMessageReaderSettings.MessageQuotas.MaxReceivedMessageSize = long.MaxValue;
		}
		using (ODataMessageReader messageReader = new ODataMessageReader(odataResponseMsg, oDataMessageReaderSettings, odataMetadata))
		{
			ITypeDescriptor rootTypeDescriptor = parameterWithDirectionReturn.GetRootTypeDescriptor();
			ODataReader reader = CreateODataEntryReader(odataMetadata, rootTypeDescriptor, messageReader);
			ODataEntryEx oDataEntryEx = ODataReaderEx.GetODataItemEx(reader) as ODataEntryEx;
			ODataEntry entry = oDataEntryEx.Entry;
			if (entry != null)
			{
				string tdName = ((!string.IsNullOrEmpty(rootTypeDescriptor.LobName)) ? rootTypeDescriptor.LobName : rootTypeDescriptor.Name);
				List<ODataProperty> list = new List<ODataProperty>(entry.Properties);
				ODataProperty oDataProperty = list.Find((ODataProperty prop) => prop.Name == tdName);
				if (oDataProperty != null && oDataProperty.Value is ODataStreamReferenceValue)
				{
					ODataStreamReferenceValue oDataStreamReferenceValue = (ODataStreamReferenceValue)oDataProperty.Value;
					result = oDataStreamReferenceValue.ReadLink;
				}
				else if (entry.MediaResource != null)
				{
					result = entry.MediaResource.ReadLink;
				}
			}
		}
		return result;
	}

	public static IEdmModel GetMetadataEdmModel(string metadataXml)
	{
		if (string.IsNullOrEmpty(metadataXml))
		{
			throw new ArgumentNullException("metadataXml");
		}
		IEdmModel edmModel = null;
		using MemoryResponseMessage memoryResponseMessage = new MemoryResponseMessage(Encoding.UTF8.GetBytes(metadataXml));
		memoryResponseMessage.SetHeader("Content-Type", "application/xml");
		using ODataMessageReader oDataMessageReader = new ODataMessageReader(memoryResponseMessage);
		return oDataMessageReader.ReadMetadataDocument();
	}

	private static ODataFormat GetODataFormatKind(string format)
	{
		ODataFormat result = ODataFormat.RawValue;
		switch (format)
		{
		case "application/atom+xml":
			result = ODataFormat.Atom;
			break;
		case "application/json":
			result = ODataFormat.VerboseJson;
			break;
		case "application/json;odata=verbose":
			result = ODataFormat.VerboseJson;
			break;
		}
		return result;
	}

	private static ODataVersion GetODataVersion(string version)
	{
		ODataVersion result = ODataVersion.V2;
		switch (version)
		{
		case "1.0":
			result = ODataVersion.V1;
			break;
		case "2.0":
			result = ODataVersion.V2;
			break;
		}
		return result;
	}

	private static DynamicType ReadODataProperties(IParameter returnParameter, ITypeDescriptorCollection childDescriptors, IEnumerable<ODataProperty> objectProperties)
	{
		DynamicType dynamicType = new DynamicType();
		List<ODataProperty> list = new List<ODataProperty>(objectProperties);
		foreach (ITypeDescriptor childDescriptor in childDescriptors)
		{
			string lobName = (string.IsNullOrEmpty(childDescriptor.LobName) ? childDescriptor.Name : childDescriptor.LobName);
			ODataProperty oDataProperty = list.Find((ODataProperty prop) => prop.Name == lobName);
			if (oDataProperty != null && oDataProperty.Value != null)
			{
				Type dotNetType = returnParameter.TypeReflector.GetDotNetType(childDescriptor);
				if (dotNetType.IsAssignableFrom(typeof(DynamicType[])))
				{
					string text = Resources.ResourceManager.GetString("ApplicationRegistry_OData_NoComplexTypeSupport");
					ULS.SendTraceTag(1446226u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, text);
					throw new InvalidOperationException(text);
				}
				if (dotNetType.IsAssignableFrom(typeof(DynamicType)))
				{
					ODataComplexValue oDataComplexValue = (ODataComplexValue)oDataProperty.Value;
					ITypeDescriptorCollection childDescriptors2 = GetChildDescriptors(childDescriptor);
					dynamicType.Add(childDescriptor.Name, ReadODataProperties(returnParameter, childDescriptors2, oDataComplexValue.Properties));
				}
				else
				{
					dynamicType.Add(childDescriptor.Name, oDataProperty.Value);
				}
			}
			else
			{
				Type dotNetType2 = returnParameter.TypeReflector.GetDotNetType(childDescriptor);
				object primitiveDefault = DotNetTypeReflector.GetPrimitiveDefault(dotNetType2);
				dynamicType.Add(childDescriptor.Name, primitiveDefault);
			}
		}
		return dynamicType;
	}

	private static ITypeDescriptorCollection GetChildDescriptors(ITypeDescriptor rootTypeDescr)
	{
		ITypeDescriptor typeDescriptor = rootTypeDescr;
		if (rootTypeDescr.IsCollection)
		{
			ITypeDescriptorCollection childTypeDescriptors = rootTypeDescr.GetChildTypeDescriptors();
			typeDescriptor = childTypeDescriptors[0];
		}
		return typeDescriptor.GetChildTypeDescriptors();
	}

	private static DynamicType ReadODataEntryProperties(ODataEntryEx entry, ITypeDescriptorCollection childDescriptors, IParameter returnParameter, bool convertToBdcTypes)
	{
		DynamicType dynamicType = new DynamicType();
		List<ODataProperty> list = new List<ODataProperty>(entry.Entry.Properties);
		ILobSystem lobSystem = null;
		foreach (ITypeDescriptor childDescriptor in childDescriptors)
		{
			string lobName = (string.IsNullOrEmpty(childDescriptor.LobName) ? childDescriptor.Name : childDescriptor.LobName);
			ODataProperty oDataProperty = list.Find((ODataProperty prop) => prop.Name == lobName);
			Type dotNetType = returnParameter.TypeReflector.GetDotNetType(childDescriptor);
			if (oDataProperty != null && oDataProperty.Value != null)
			{
				if (dotNetType.IsAssignableFrom(typeof(DynamicType[])))
				{
					throw new InvalidOperationException("OData does not support array of complex types in the input.");
				}
				if (dotNetType.IsAssignableFrom(typeof(DynamicType)))
				{
					ODataComplexValue oDataComplexValue = (ODataComplexValue)oDataProperty.Value;
					ITypeDescriptorCollection childDescriptors2 = GetChildDescriptors(childDescriptor);
					dynamicType.Add(childDescriptor.Name, ReadODataProperties(returnParameter, childDescriptors2, oDataComplexValue.Properties));
					continue;
				}
				if (!convertToBdcTypes)
				{
					dynamicType.Add(childDescriptor.Name, oDataProperty.Value);
					continue;
				}
				object value = oDataProperty.Value;
				if (lobSystem == null)
				{
					lobSystem = returnParameter.GetMethod().GetDataClass().GetLobSystem();
				}
				ConvertValueType(oDataProperty.Value.GetType(), dotNetType, lobSystem, ref value);
				dynamicType.Add(childDescriptor.Name, value);
				continue;
			}
			bool flag = true;
			if (dotNetType.IsAssignableFrom(typeof(DynamicType)) || dotNetType.IsAssignableFrom(typeof(DynamicType[])))
			{
				string oDataItemNavigationLink = ODataMethodPropertyParser.GetODataItemNavigationLink(childDescriptor);
				if (!string.IsNullOrEmpty(oDataItemNavigationLink))
				{
					ITypeDescriptorCollection childDescriptors3 = GetChildDescriptors(childDescriptor);
					ODataItemEx childItem = entry.GetChildItem(oDataItemNavigationLink);
					if (childItem != null)
					{
						if (dotNetType.IsAssignableFrom(typeof(DynamicType)))
						{
							ODataEntryEx entry2 = childItem as ODataEntryEx;
							DynamicType value2 = ReadODataEntryProperties(entry2, childDescriptors3, returnParameter, convertToBdcTypes);
							dynamicType.Add(childDescriptor.Name, value2);
							flag = false;
						}
						else if (childItem is ODataFeedEx feed)
						{
							List<DynamicType> list2 = ReadODataFeedProperties(feed, childDescriptors3, returnParameter);
							dynamicType.Add(childDescriptor.Name, list2.ToArray());
							flag = false;
						}
					}
				}
			}
			if (flag)
			{
				Type dotNetType2 = returnParameter.TypeReflector.GetDotNetType(childDescriptor);
				object primitiveDefault = DotNetTypeReflector.GetPrimitiveDefault(dotNetType2);
				dynamicType.Add(childDescriptor.Name, primitiveDefault);
			}
		}
		return dynamicType;
	}

	private static List<DynamicType> ReadODataFeedProperties(ODataFeedEx feed, ITypeDescriptorCollection childDescriptors, IParameter returnParameter)
	{
		List<DynamicType> list = new List<DynamicType>();
		foreach (ODataItemEx childItem in feed.ChildItems)
		{
			ODataEntryEx entry = childItem as ODataEntryEx;
			DynamicType item = ReadODataEntryProperties(entry, childDescriptors, returnParameter, convertToBdcTypes: false);
			list.Add(item);
		}
		return list;
	}

	private static ODataProperty ReadProperty(IEdmModel odataMetadata, ITypeDescriptor rootTypeDescr, ODataMessageReader messageReader)
	{
		ODataProperty oDataProperty = null;
		string oDataEntityType = ODataMethodPropertyParser.GetODataEntityType(rootTypeDescr);
		if (string.IsNullOrEmpty(oDataEntityType))
		{
			return messageReader.ReadProperty();
		}
		IEdmSchemaType edmSchemaType = FindODataEdmEntityType(odataMetadata, oDataEntityType);
		IEdmComplexType complexType = edmSchemaType as IEdmComplexType;
		return messageReader.ReadProperty(new EdmComplexTypeReference(complexType, isNullable: true));
	}

	private static ODataCollectionReader CreateODataCollectionReader(IEdmModel odataMetadata, ITypeDescriptor rootTypeDescr, ODataMessageReader messageReader)
	{
		string oDataEntityType = ODataMethodPropertyParser.GetODataEntityType(rootTypeDescr);
		ODataCollectionReader oDataCollectionReader = null;
		if (string.IsNullOrEmpty(oDataEntityType))
		{
			return messageReader.CreateODataCollectionReader();
		}
		IEdmSchemaType edmSchemaType = FindODataEdmEntityType(odataMetadata, oDataEntityType);
		IEdmComplexType complexType = edmSchemaType as IEdmComplexType;
		return messageReader.CreateODataCollectionReader(new EdmComplexTypeReference(complexType, isNullable: true));
	}

	private static ODataReader CreateODataEntryReader(IEdmModel odataMetadata, ITypeDescriptor rootTypeDescr, ODataMessageReader messageReader)
	{
		string oDataEntityType = ODataMethodPropertyParser.GetODataEntityType(rootTypeDescr);
		ODataReader oDataReader = null;
		if (string.IsNullOrEmpty(oDataEntityType) || odataMetadata == null)
		{
			return messageReader.CreateODataEntryReader();
		}
		IEdmSchemaType edmSchemaType = FindODataEdmEntityType(odataMetadata, oDataEntityType);
		IEdmEntityType entityType = edmSchemaType as IEdmEntityType;
		return messageReader.CreateODataEntryReader(entityType);
	}

	private static ODataReader CreateODataFeedReader(IEdmModel odataMetadata, ITypeDescriptor rootTypeDescr, ODataMessageReader messageReader)
	{
		string oDataEntityType = ODataMethodPropertyParser.GetODataEntityType(rootTypeDescr);
		ODataReader oDataReader = null;
		if (string.IsNullOrEmpty(oDataEntityType))
		{
			return messageReader.CreateODataFeedReader();
		}
		IEdmSchemaType edmSchemaType = FindODataEdmEntityType(odataMetadata, oDataEntityType);
		IEdmEntityType expectedBaseEntityType = edmSchemaType as IEdmEntityType;
		return messageReader.CreateODataFeedReader(expectedBaseEntityType);
	}

	private static IEdmSchemaType FindODataEdmEntityType(IEdmModel odataMetadata, string entityType)
	{
		IEdmSchemaType edmSchemaType = odataMetadata.FindType(entityType);
		if (edmSchemaType == null)
		{
			string text = string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_OData_MissingEntityType"), new object[1] { entityType });
			ULS.SendTraceTag(1446227u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, text);
			throw new InvalidOperationException(text);
		}
		return edmSchemaType;
	}

	private static ODataMessageReader CreateODataMessageReader(IODataResponseMessage responseMessage, ODataMessageReaderSettings settings, IEdmModel edmModel)
	{
		ODataMessageReader oDataMessageReader = null;
		if (edmModel == null)
		{
			return new ODataMessageReader(responseMessage, settings);
		}
		return new ODataMessageReader(responseMessage, settings, edmModel);
	}

	private static void ConvertValueType(Type fromType, Type toType, ILobSystem lobSystem, ref object value)
	{
		if (!toType.IsAssignableFrom(fromType))
		{
			TypeConversion typeConversion = new TypeConversion(fromType.ToString(), toType.ToString(), CultureInfo.CurrentCulture.ToString());
			typeConversion.Initialize(lobSystem);
			typeConversion.Apply(ref value);
		}
	}
}
