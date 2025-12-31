using System;
using System.Globalization;
using System.IO;
using System.Net;
using System.Reflection;
using System.Web.Services.Protocols;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.WebService;

internal static class WebServiceSystemPropertyParser
{
	internal static WebProxy GetWebProxy(INamedPropertyDictionary lobSystemInstanceProperties)
	{
		if (lobSystemInstanceProperties == null)
		{
			throw new ArgumentNullException("lobSystemInstanceProperties");
		}
		WebProxy result = null;
		if (lobSystemInstanceProperties.ContainsKey("WebProxyServerConfiguration"))
		{
			string text = lobSystemInstanceProperties["WebProxyServerConfiguration"] as string;
			WebProxy webProxy = ((text == null) ? (lobSystemInstanceProperties["WebProxyServerConfiguration"] as WebProxy) : null);
			if (!string.IsNullOrEmpty(text))
			{
				result = new WebProxy(text.Trim());
			}
			else
			{
				if (webProxy == null)
				{
					throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemPropertyParser_cs0"), new object[2] { "WebProxyServerConfiguration", text }));
				}
				result = webProxy;
			}
		}
		return result;
	}

	internal static HttpAuthenticationMode GetHttpAuthenticationMode(INamedPropertyDictionary metadataObjectProperties, string authenticationModePropertyName)
	{
		if (metadataObjectProperties == null)
		{
			throw new ArgumentNullException("metadataObjectProperties");
		}
		HttpAuthenticationMode httpAuthenticationMode = HttpAuthenticationMode.PassThrough;
		if (metadataObjectProperties.ContainsKey(authenticationModePropertyName))
		{
			string text = metadataObjectProperties[authenticationModePropertyName] as string;
			if (string.IsNullOrEmpty(text))
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemPropertyParser_cs1"), new object[2]
				{
					authenticationModePropertyName,
					metadataObjectProperties[authenticationModePropertyName]
				}));
			}
			httpAuthenticationMode = (HttpAuthenticationMode)Enum.Parse(typeof(HttpAuthenticationMode), text.Trim());
		}
		ULS.SendTraceTag(1651127090u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Monitorable, "Chose {0} auth mode", httpAuthenticationMode);
		return httpAuthenticationMode;
	}

	internal static string GetWebServiceProxyNamespace(INamedPropertyDictionary lobSystemProperties)
	{
		if (lobSystemProperties == null)
		{
			throw new ArgumentNullException("lobSystemProperties");
		}
		if (lobSystemProperties.ContainsKey("WebServiceProxyNamespace"))
		{
			string text = lobSystemProperties["WebServiceProxyNamespace"] as string;
			if (!string.IsNullOrEmpty(text))
			{
				return text.Trim();
			}
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemPropertyParser_cs2"), new object[1] { "WebServiceProxyNamespace" }));
		}
		throw new MissingMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemPropertyParser_cs3"), new object[1] { "WebServiceProxyNamespace" }));
	}

	internal static string GetWebServiceProxyProtocol(INamedPropertyDictionary lobSystemProperties)
	{
		if (lobSystemProperties == null)
		{
			throw new ArgumentNullException("lobSystemProperties");
		}
		string result = "SOAP";
		if (lobSystemProperties.ContainsKey("WebServiceProxyProtocol"))
		{
			result = lobSystemProperties["WebServiceProxyProtocol"] as string;
			if (string.IsNullOrEmpty(result))
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemPropertyParser_cs2"), new object[1] { "WebServiceProxyProtocol" }));
			}
			result = result.Trim();
		}
		return result;
	}

	internal static Uri GetUri(INamedPropertyDictionary metadataObjectProperties, string uriPropertyName)
	{
		if (metadataObjectProperties == null)
		{
			throw new ArgumentNullException("metadataObjectProperties");
		}
		Uri uri = null;
		if (metadataObjectProperties.ContainsKey(uriPropertyName))
		{
			string text = metadataObjectProperties[uriPropertyName] as string;
			if (!string.IsNullOrEmpty(text))
			{
				try
				{
					return new Uri(text.Trim());
				}
				catch (UriFormatException inner)
				{
					throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemPropertyParser_cs4"), new object[2] { uriPropertyName, text }), inner);
				}
			}
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemPropertyParser_cs1"), new object[2] { uriPropertyName, text }));
		}
		throw new MissingMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemPropertyParser_cs5"), new object[1] { uriPropertyName }));
	}

	internal static Type GetWebServicePortProxyType(INamedPropertyDictionary properties, Assembly proxyAssembly)
	{
		return GetWebServiceProxyTypeInternal("WebServicePortProxyType", properties, proxyAssembly);
	}

	internal static Type GetWebServiceProxyType(INamedPropertyDictionary properties)
	{
		return GetWebServiceProxyTypeInternal("WebServiceProxyType", properties, null);
	}

	private static Type GetWebServiceProxyTypeInternal(string proxyTypePropertyName, INamedPropertyDictionary lobSystemProperties, Assembly assembly)
	{
		if (lobSystemProperties == null)
		{
			throw new ArgumentNullException("lobSystemProperties");
		}
		string text = null;
		Type type = null;
		if (lobSystemProperties.ContainsKey(proxyTypePropertyName))
		{
			if (!(lobSystemProperties[proxyTypePropertyName] is string text2))
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemPropertyParser_cs7"), new object[2]
				{
					"WebServiceProxyType",
					lobSystemProperties[proxyTypePropertyName]
				}));
			}
			text = text2.Trim();
			try
			{
				type = ((!(assembly == null)) ? assembly.GetType(text, throwOnError: true) : Type.GetType(text, throwOnError: true));
			}
			catch (TypeLoadException inner)
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemPropertyParser_cs6"), new object[1] { text }), inner);
			}
			catch (FileNotFoundException inner2)
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemPropertyParser_cs6"), new object[1] { text }), inner2);
			}
			catch (FileLoadException inner3)
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemPropertyParser_cs6"), new object[1] { text }), inner3);
			}
			catch (ArgumentException inner4)
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemPropertyParser_cs6"), new object[1] { text }), inner4);
			}
			if (!type.IsSubclassOf(typeof(HttpWebClientProtocol)))
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemPropertyParser_cs8"), new object[1] { text }));
			}
		}
		return type;
	}
}
