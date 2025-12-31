using System;
using System.Globalization;
using System.Net;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.SystemSpecific.OData;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.OData;

internal static class ODataSystemPropertyParser
{
	internal static ODataAuthenticationMode GetAuthenticationMode(INamedPropertyDictionary metadataObjectProperties, string authenticationModePropertyName)
	{
		if (metadataObjectProperties == null)
		{
			throw new ArgumentNullException("metadataObjectProperties");
		}
		if (string.IsNullOrEmpty(authenticationModePropertyName))
		{
			throw new ArgumentNullException("authenticationModePropertyName");
		}
		ODataAuthenticationMode result = ODataAuthenticationMode.PassThrough;
		if (metadataObjectProperties.ContainsKey(authenticationModePropertyName))
		{
			string text = metadataObjectProperties[authenticationModePropertyName] as string;
			if (string.IsNullOrEmpty(text))
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataSystemPropertyParser_cs1"), new object[2]
				{
					authenticationModePropertyName,
					metadataObjectProperties[authenticationModePropertyName]
				}));
			}
			if (!Enum.TryParse<ODataAuthenticationMode>(text.Trim(), ignoreCase: true, out result))
			{
				ULS.SendTraceTag(1853209u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Unknown OData Authentication Mode value : {0}. Reverting to PassThrough authentication.", text);
				result = ODataAuthenticationMode.PassThrough;
			}
		}
		return result;
	}

	internal static WebProxy GetWebProxy(INamedPropertyDictionary metadataObjectProperties, string webProxyConfigurationPropertyName)
	{
		if (metadataObjectProperties == null)
		{
			throw new ArgumentNullException("metadataObjectProperties");
		}
		if (string.IsNullOrEmpty(webProxyConfigurationPropertyName))
		{
			throw new ArgumentNullException("webProxyConfigurationPropertyName");
		}
		if (metadataObjectProperties.ContainsKey(webProxyConfigurationPropertyName))
		{
			object obj = metadataObjectProperties[webProxyConfigurationPropertyName];
			string text2;
			if (obj is string text && (text2 = text.Trim()).Length != 0)
			{
				if (text2.Equals("Default", StringComparison.OrdinalIgnoreCase))
				{
					return null;
				}
				return new WebProxy(new Uri(text2));
			}
			Uri uri = obj as Uri;
			if (uri != null)
			{
				return new WebProxy(uri);
			}
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataSystemPropertyParser_cs0"), new object[2] { "ODataProxyServerConfiguration", obj }));
		}
		return null;
	}

	internal static string GetUri(INamedPropertyDictionary properties, string uriPropertyName)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (properties.ContainsKey(uriPropertyName))
		{
			string text = properties[uriPropertyName] as string;
			if (!string.IsNullOrEmpty(text))
			{
				return text.Trim();
			}
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataSystemPropertyParser_cs2"), new object[1] { uriPropertyName }));
		}
		throw new MissingMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataSystemPropertyParser_cs5"), new object[1] { uriPropertyName }));
	}

	internal static string GetODataServiceVersion(INamedPropertyDictionary lobSystemProperties)
	{
		string text = "2.0";
		if (lobSystemProperties == null)
		{
			throw new ArgumentNullException("lobSystemProperties");
		}
		if (lobSystemProperties.ContainsKey("ODataServicesVersion"))
		{
			text = lobSystemProperties["ODataServicesVersion"] as string;
			if (string.Compare(text, "1.0", StringComparison.OrdinalIgnoreCase) != 0 && string.Compare(text, "2.0", StringComparison.OrdinalIgnoreCase) != 0)
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataSystemPropertyParser_cs4"), new object[2] { "ODataServicesVersion", text }));
			}
		}
		return text;
	}

	internal static string GetODataFormat(INamedPropertyDictionary lobSystemProperties)
	{
		string text = null;
		if (lobSystemProperties == null)
		{
			throw new ArgumentNullException("lobSystemProperties");
		}
		if (lobSystemProperties.ContainsKey("ODataFormat"))
		{
			text = lobSystemProperties["ODataFormat"] as string;
			if (string.Compare(text, "application/atom+xml", StringComparison.OrdinalIgnoreCase) != 0 && string.Compare(text, "application/json", StringComparison.OrdinalIgnoreCase) != 0 && string.Compare(text, "application/xml", StringComparison.OrdinalIgnoreCase) != 0)
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataSystemPropertyParser_cs4"), new object[2] { "ODataFormat", text }));
			}
		}
		return text;
	}

	internal static bool GetBoolean(INamedPropertyDictionary properties, string propertyName, bool defaultValue)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (string.IsNullOrWhiteSpace(propertyName))
		{
			throw new ArgumentNullException("propertyName");
		}
		bool result = defaultValue;
		if (properties.ContainsKey(propertyName))
		{
			object obj = properties[propertyName];
			try
			{
				result = (bool)obj;
			}
			catch (InvalidCastException)
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataSystemPropertyParser_cs1"), new object[2] { propertyName, obj }));
			}
		}
		return result;
	}

	internal static ODataExtensionProvider GetODataExtensionProvider(string providerName)
	{
		ODataExtensionProvider result = null;
		if (!string.IsNullOrEmpty(providerName))
		{
			Type type = null;
			try
			{
				type = Type.GetType(providerName.Trim());
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1888774u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exeception in instantiating the ODataExtensionProvider. Provide Name : {0}", providerName);
				ULS.SendTraceTag(1888775u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex.ToString());
			}
			if (type != null)
			{
				try
				{
					result = (ODataExtensionProvider)Activator.CreateInstance(type);
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(1888776u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exeception in instantiating the ODataExtensionProvider. Provide Name : {0}", providerName);
					ULS.SendTraceTag(1888777u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex2.ToString());
				}
			}
		}
		return result;
	}

	internal static string GetODataExtensionProviderProperty(INamedPropertyDictionary lobProperties)
	{
		string result = null;
		string text = null;
		text = "ODataExtensionProvider";
		if (lobProperties.ContainsKey(text))
		{
			result = lobProperties[text] as string;
		}
		return result;
	}

	internal static string GetConnectionSettingsId(INamedPropertyDictionary namedProperties)
	{
		string text = string.Empty;
		if (namedProperties.ContainsKey("ODataConnectionSettingsId"))
		{
			text = (string)namedProperties["ODataConnectionSettingsId"];
			if (string.IsNullOrWhiteSpace(text))
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataSystemPropertyParser_cs1"), new object[2]
				{
					"ODataConnectionSettingsId",
					string.Empty
				}));
			}
		}
		return text;
	}
}
