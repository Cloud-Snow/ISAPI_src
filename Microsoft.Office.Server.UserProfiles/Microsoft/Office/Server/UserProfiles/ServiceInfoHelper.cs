using System;
using System.Collections.Generic;
using System.IO;
using System.Xml;
using System.Xml.Serialization;
using Microsoft.Office.Server.Directory;
using Microsoft.Online.ServiceExtensions.ExtensibilitySchema;
using Microsoft.SharePoint.Administration.SPOnlineProvisioning;

namespace Microsoft.Office.Server.UserProfiles;

internal static class ServiceInfoHelper
{
	internal const string SharePointCommonServiceInstance = "sharepoint/*";

	internal const string SharePointServiceInstancePrefix = "sharepoint/";

	internal static IDictionary<string, ServiceParameterType> LoadServiceParameters(ServiceExtension serviceExtension)
	{
		Dictionary<string, ServiceParameterType> dictionary = new Dictionary<string, ServiceParameterType>(StringComparer.OrdinalIgnoreCase);
		if (serviceExtension != null && serviceExtension.ServiceParameters != null)
		{
			ServiceParameterType[] serviceParameter = serviceExtension.ServiceParameters.ServiceParameter;
			if (serviceParameter != null && serviceParameter.Length > 0)
			{
				ServiceParameterType[] array = serviceParameter;
				foreach (ServiceParameterType serviceParameterType in array)
				{
					dictionary.Add(serviceParameterType.Name, serviceParameterType);
				}
			}
		}
		return dictionary;
	}

	internal static bool TryLoadInstanceId(ServiceInfoValue serviceInfo, out Guid instanceId)
	{
		bool result = false;
		instanceId = Guid.Empty;
		if (serviceInfo.ServiceExtension != null)
		{
			IDictionary<string, ServiceParameterType> dictionary = LoadServiceParameters(serviceInfo.ServiceExtension);
			if (dictionary != null)
			{
				ServiceParameterType value = null;
				if (dictionary.TryGetValue(ServiceParameter.InstanceId.ToString(), out value) && value != null && !string.IsNullOrWhiteSpace(value.Value))
				{
					result = Guid.TryParse(value.Value, out instanceId);
				}
			}
		}
		return result;
	}

	internal static ServiceInfoValue FindSharePointCommonServiceInfo(string[] serviceInfoXmlValues)
	{
		ServiceInfoValue result = null;
		if (serviceInfoXmlValues != null)
		{
			foreach (string text in serviceInfoXmlValues)
			{
				if (!string.IsNullOrWhiteSpace(text) && TryDeserialize<ServiceInfoValue>(text, out var value) && IsSharePointCommonServiceInfo(value))
				{
					result = value;
					break;
				}
			}
		}
		return result;
	}

	internal static bool IsSharePointInstanceServiceInfo(ServiceInfo serviceInfo)
	{
		if (serviceInfo != null && serviceInfo.ServiceInstance != null && serviceInfo.ServiceInstance.StartsWith("sharepoint/", StringComparison.OrdinalIgnoreCase))
		{
			return !"sharepoint/*".Equals(serviceInfo.ServiceInstance, StringComparison.OrdinalIgnoreCase);
		}
		return false;
	}

	internal static bool IsSharePointCommonServiceInfo(ServiceInfoValue serviceInfo)
	{
		if (serviceInfo != null)
		{
			return "sharepoint/*".Equals(serviceInfo.ServiceInstance, StringComparison.OrdinalIgnoreCase);
		}
		return false;
	}

	internal static bool TryDeserialize<T>(string xml, out T value) where T : class
	{
		value = null;
		try
		{
			XmlSerializer xmlSerializer = new XmlSerializer(typeof(T));
			using (StringReader textReader = new StringReader(xml))
			{
				value = xmlSerializer.Deserialize(textReader) as T;
			}
			return true;
		}
		catch (InvalidOperationException)
		{
			return false;
		}
		catch (XmlException)
		{
			return false;
		}
	}
}
