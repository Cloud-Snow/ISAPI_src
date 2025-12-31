using System;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Security.Principal;
using System.ServiceModel;
using System.ServiceModel.Channels;
using System.Text.RegularExpressions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.SystemSpecific.Wcf;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.Wcf;

internal static class WcfSystemPropertyParser
{
	internal static Uri GetWebProxyUri(INamedPropertyDictionary lobSystemInstanceProperties, string webProxyConfigurationPropertyName, out bool useDefaultWebProxy)
	{
		if (lobSystemInstanceProperties == null)
		{
			throw new ArgumentNullException("lobSystemInstanceProperties");
		}
		if (string.IsNullOrEmpty(webProxyConfigurationPropertyName))
		{
			throw new ArgumentNullException("webProxyConfigurationPropertyName");
		}
		useDefaultWebProxy = false;
		if (lobSystemInstanceProperties.ContainsKey(webProxyConfigurationPropertyName))
		{
			object obj = lobSystemInstanceProperties[webProxyConfigurationPropertyName];
			string text2;
			if (obj is string text && (text2 = text.Trim()).Length != 0)
			{
				if (text2.Equals("Default", StringComparison.OrdinalIgnoreCase))
				{
					useDefaultWebProxy = true;
					return null;
				}
				try
				{
					return new Uri(text2);
				}
				catch (UriFormatException)
				{
				}
			}
			else
			{
				Uri uri = obj as Uri;
				if (uri != null)
				{
					return uri;
				}
			}
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs0"), new object[2] { "WebProxyServerConfiguration", obj }));
		}
		return null;
	}

	internal static WcfAuthenticationMode GetWcfAuthenticationMode(INamedPropertyDictionary lobSystemInstanceProperties, string authenticationModePropertyName)
	{
		if (lobSystemInstanceProperties == null)
		{
			throw new ArgumentNullException("lobSystemInstanceProperties");
		}
		if (string.IsNullOrEmpty(authenticationModePropertyName))
		{
			throw new ArgumentNullException("authenticationModePropertyName");
		}
		WcfAuthenticationMode wcfAuthenticationMode = WcfAuthenticationMode.PassThrough;
		if (lobSystemInstanceProperties.ContainsKey(authenticationModePropertyName))
		{
			string text = lobSystemInstanceProperties[authenticationModePropertyName] as string;
			if (string.IsNullOrEmpty(text))
			{
				ULS.SendTraceTag(1630893111u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "'{0}' property was not of type '{1}'", authenticationModePropertyName, typeof(WcfAuthenticationMode));
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs1"), new object[2] { authenticationModePropertyName, text }));
			}
			try
			{
				wcfAuthenticationMode = (WcfAuthenticationMode)Enum.Parse(typeof(WcfAuthenticationMode), text);
			}
			catch (ArgumentException ex)
			{
				ULS.SendTraceTag(1630893110u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Unable to convert '{0}' to WcfAuthenticationMode. Exception : {1}", text, ex.ToString());
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs1"), new object[2] { authenticationModePropertyName, text }));
			}
		}
		ULS.SendTraceTag(1630893112u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Chose '{0}' auth mode", wcfAuthenticationMode.ToString());
		return wcfAuthenticationMode;
	}

	internal static WcfSerializerMode GetWcfSerializerMode(INamedPropertyDictionary lobSystemProperties)
	{
		if (lobSystemProperties == null)
		{
			throw new ArgumentNullException("lobSystemProperties");
		}
		string text = "WcfSerializer";
		WcfSerializerMode wcfSerializerMode = WcfSerializerMode.Default;
		if (lobSystemProperties.ContainsKey(text))
		{
			string text2 = lobSystemProperties[text] as string;
			if (string.IsNullOrEmpty(text2))
			{
				ULS.SendTraceTag(1664562035u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "'{0}' property was not of type '{1}'", text, typeof(WcfSerializerMode));
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs1"), new object[2]
				{
					text,
					lobSystemProperties[text]
				}));
			}
			try
			{
				wcfSerializerMode = (WcfSerializerMode)Enum.Parse(typeof(WcfSerializerMode), text2);
			}
			catch (ArgumentException ex)
			{
				ULS.SendTraceTag(1664562034u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Unable to convert '{0}' to WcfSerializerMode. Exception : {1}", text2, ex.ToString());
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs1"), new object[2]
				{
					text,
					lobSystemProperties[text]
				}));
			}
		}
		ULS.SendTraceTag(1664562036u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Chose '{0}' serializer mode", wcfSerializerMode.ToString());
		return wcfSerializerMode;
	}

	internal static TokenImpersonationLevel GetWcfImpersonationLevel(INamedPropertyDictionary lobSystemInstanceProperties)
	{
		string text = "WcfImpersonationLevel";
		if (lobSystemInstanceProperties == null)
		{
			throw new ArgumentNullException("lobSystemInstanceProperties");
		}
		TokenImpersonationLevel tokenImpersonationLevel = TokenImpersonationLevel.Impersonation;
		if (lobSystemInstanceProperties.ContainsKey(text))
		{
			object obj = lobSystemInstanceProperties[text];
			if (obj != null && obj is TokenImpersonationLevel)
			{
				tokenImpersonationLevel = (TokenImpersonationLevel)obj;
			}
			else
			{
				if (!(obj is string text2) || string.IsNullOrEmpty(text2))
				{
					ULS.SendTraceTag(1630893153u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "'{0}' property was not of type '{1}'", text, typeof(TokenImpersonationLevel));
					throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs1"), new object[2] { text, obj }));
				}
				try
				{
					tokenImpersonationLevel = (TokenImpersonationLevel)Enum.Parse(typeof(TokenImpersonationLevel), text2);
				}
				catch (ArgumentException ex)
				{
					ULS.SendTraceTag(1630893113u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Unable to convert '{0}' to TokenImpersonationLevel. Exception : {1}", text2, ex.ToString());
					throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs1"), new object[2] { text, obj }));
				}
			}
		}
		ULS.SendTraceTag(1630893154u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Chose '{0}' impersonation level", tokenImpersonationLevel.ToString());
		return tokenImpersonationLevel;
	}

	internal static MetadataDiscoveryMode GetMetadataDiscoveryMode(INamedPropertyDictionary lobSystemProperties, string metadataDiscoveryModePropertyName)
	{
		if (lobSystemProperties == null)
		{
			throw new ArgumentNullException("lobSystemProperties");
		}
		if (string.IsNullOrEmpty(metadataDiscoveryModePropertyName))
		{
			throw new ArgumentNullException("metadataDiscoveryModePropertyName");
		}
		MetadataDiscoveryMode metadataDiscoveryMode = MetadataDiscoveryMode.WsMetadataExchange;
		if (lobSystemProperties.ContainsKey(metadataDiscoveryModePropertyName))
		{
			string text = lobSystemProperties[metadataDiscoveryModePropertyName] as string;
			if (string.IsNullOrEmpty(text))
			{
				ULS.SendTraceTag(1630893156u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "'{0}' property was not of type '{1}'", metadataDiscoveryModePropertyName, typeof(MetadataDiscoveryMode));
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs1"), new object[2]
				{
					metadataDiscoveryModePropertyName,
					lobSystemProperties[metadataDiscoveryModePropertyName]
				}));
			}
			try
			{
				metadataDiscoveryMode = (MetadataDiscoveryMode)Enum.Parse(typeof(MetadataDiscoveryMode), text);
			}
			catch (ArgumentException ex)
			{
				ULS.SendTraceTag(1630893155u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Unable to convert '{0}' to MetadataDiscoveryMode. Exception : {1}", text, ex.ToString());
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs1"), new object[2]
				{
					metadataDiscoveryModePropertyName,
					lobSystemProperties[metadataDiscoveryModePropertyName]
				}));
			}
		}
		ULS.SendTraceTag(1630893157u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Chose '{0}' auth mode", metadataDiscoveryMode.ToString());
		return metadataDiscoveryMode;
	}

	internal static string GetWcfProxyNamespace(INamedPropertyDictionary lobSystemProperties)
	{
		if (lobSystemProperties == null)
		{
			throw new ArgumentNullException("lobSystemProperties");
		}
		if (lobSystemProperties.ContainsKey("WcfProxyNamespace"))
		{
			object obj = lobSystemProperties["WcfProxyNamespace"];
			if (obj is string text)
			{
				string text2 = text.Trim();
				if (text2.Length != 0)
				{
					return text2;
				}
			}
			ULS.SendTraceTag(1630893158u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "'{0}' property does not contain valid Type of System.String.", "WcfProxyNamespace");
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs2"), new object[1] { "WcfProxyNamespace" }));
		}
		ULS.SendTraceTag(1630893159u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "'{0}' property was not defined in LobSystem properties.", "WcfProxyNamespace");
		throw new MissingMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs3"), new object[1] { "WcfProxyNamespace" }));
	}

	internal static Type GetWcfPortProxyType(INamedPropertyDictionary properties, Assembly proxyAssembly)
	{
		return GetWcfClientBaseTypeInternal("WcfPortProxyType", properties, proxyAssembly);
	}

	internal static Type GetWcfClientBaseType(INamedPropertyDictionary properties)
	{
		return GetWcfClientBaseTypeInternal("WcfPortProxyType", properties, null);
	}

	internal static Uri GetUri(INamedPropertyDictionary metadataObjectProperties, string uriPropertyName)
	{
		if (metadataObjectProperties == null)
		{
			throw new ArgumentNullException("metadataObjectProperties");
		}
		if (string.IsNullOrEmpty(uriPropertyName))
		{
			throw new ArgumentNullException("uriPropertyName");
		}
		Uri uri = null;
		if (metadataObjectProperties.ContainsKey(uriPropertyName))
		{
			object obj = metadataObjectProperties[uriPropertyName];
			if (obj is string text)
			{
				try
				{
					return new Uri(text.Trim());
				}
				catch (UriFormatException inner)
				{
					throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs4"), new object[2] { uriPropertyName, obj }), inner);
				}
			}
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs1"), new object[2] { uriPropertyName, obj }));
		}
		throw new MissingMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs5"), new object[1] { uriPropertyName }));
	}

	internal static Uri[] GetUris(INamedPropertyDictionary metadataObjectProperties, string uriPropertyName)
	{
		if (metadataObjectProperties == null)
		{
			throw new ArgumentNullException("metadataObjectProperties");
		}
		if (string.IsNullOrEmpty(uriPropertyName))
		{
			throw new ArgumentNullException("uriPropertyName");
		}
		Uri[] array = null;
		if (metadataObjectProperties.ContainsKey(uriPropertyName))
		{
			object obj = metadataObjectProperties[uriPropertyName];
			if (obj is string text)
			{
				string input = text.Trim();
				string[] array2 = Regex.Split(input, "\\s+");
				array = new Uri[array2.Length];
				for (int i = 0; i < array2.Length; i++)
				{
					try
					{
						string text2 = array2[i];
						array[i] = new Uri(text2.Trim());
					}
					catch (UriFormatException inner)
					{
						throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs4"), new object[2] { uriPropertyName, obj }), inner);
					}
				}
				return array;
			}
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs1"), new object[2] { uriPropertyName, obj }));
		}
		throw new MissingMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs5"), new object[1] { uriPropertyName }));
	}

	internal static string GetWcfBindingProviderTypeName(INamedPropertyDictionary lobSystemInstanceProperties, bool throwIfNotFound)
	{
		if (lobSystemInstanceProperties == null)
		{
			throw new ArgumentNullException("lobSystemInstanceProperties");
		}
		string text = null;
		if (lobSystemInstanceProperties.ContainsKey("WcfBindingProviderImplementation"))
		{
			text = lobSystemInstanceProperties["WcfBindingProviderImplementation"] as string;
			if (text != null)
			{
				text = text.Trim();
			}
		}
		if (text == null && throwIfNotFound)
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_WcfSystemPropertyParser_InvalidBindingProviderPropertyType"), new object[1] { "WcfBindingProviderImplementation" }));
		}
		return text;
	}

	internal static IWcfBindingProvider GetWcfBindingProvider(string wcfBindingProviderTypeName)
	{
		if (string.IsNullOrEmpty(wcfBindingProviderTypeName))
		{
			throw new ArgumentNullException("wcfBindingProviderTypeName");
		}
		Type type = null;
		try
		{
			type = Type.GetType(wcfBindingProviderTypeName.Trim(), throwOnError: true);
		}
		catch (TypeLoadException inner)
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_WcfSystemPropertyParser_BadBindingProvider"), new object[2] { "WcfBindingProviderImplementation", wcfBindingProviderTypeName }), inner);
		}
		catch (FileNotFoundException inner2)
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_WcfSystemPropertyParser_BadBindingProvider"), new object[2] { "WcfBindingProviderImplementation", wcfBindingProviderTypeName }), inner2);
		}
		catch (FileLoadException inner3)
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_WcfSystemPropertyParser_BadBindingProvider"), new object[2] { "WcfBindingProviderImplementation", wcfBindingProviderTypeName }), inner3);
		}
		catch (ArgumentException inner4)
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_WcfSystemPropertyParser_BadBindingProvider"), new object[2] { "WcfBindingProviderImplementation", wcfBindingProviderTypeName }), inner4);
		}
		IWcfBindingProvider wcfBindingProvider = null;
		try
		{
			return (IWcfBindingProvider)Activator.CreateInstance(type);
		}
		catch (InvalidCastException inner5)
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_WcfSystemPropertyParser_IncorrectBindingProviderExtendedType"), new object[3]
			{
				"WcfBindingProviderImplementation",
				wcfBindingProviderTypeName,
				typeof(IWcfBindingProvider)
			}), inner5);
		}
		catch (MissingMethodException inner6)
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_WcfSystemPropertyParser_IncorrectBindingProviderExtendedType"), new object[3]
			{
				"WcfBindingProviderImplementation",
				wcfBindingProviderTypeName,
				typeof(IWcfBindingProvider)
			}), inner6);
		}
		catch (TargetInvocationException ex)
		{
			if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High))
			{
				ULS.SendTraceTag(1630893161u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Error while instantiating WCF Binding Provider Type: " + type.AssemblyQualifiedName);
				Exception ex2 = ex;
				int num = 1;
				while (ex2 != null)
				{
					ULS.SendTraceTag(1630893162u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Inner exception " + num + ": ");
					ULS.SendTraceTag(1630893163u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex2.ToString());
					ex2 = ex2.InnerException;
					num++;
				}
			}
			throw ex.InnerException;
		}
	}

	internal static Type GetSoapHeaderType(INamedPropertyDictionary lobSystemInstanceProperties, string soapHeaderTypePropertyName)
	{
		if (lobSystemInstanceProperties == null)
		{
			throw new ArgumentNullException("lobSystemInstanceProperties");
		}
		if (string.IsNullOrEmpty(soapHeaderTypePropertyName))
		{
			throw new ArgumentNullException("soapHeaderTypePropertyName");
		}
		if (lobSystemInstanceProperties.ContainsKey(soapHeaderTypePropertyName))
		{
			object obj = lobSystemInstanceProperties[soapHeaderTypePropertyName];
			if (obj is string text)
			{
				Type type;
				try
				{
					type = Type.GetType(text, throwOnError: true);
				}
				catch (TypeLoadException inner)
				{
					throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_WcfSystemPropertyParser_BadCustomSoapHeader"), new object[2] { soapHeaderTypePropertyName, text }), inner);
				}
				catch (FileNotFoundException inner2)
				{
					throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_WcfSystemPropertyParser_BadCustomSoapHeader"), new object[2] { soapHeaderTypePropertyName, text }), inner2);
				}
				catch (FileLoadException inner3)
				{
					throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_WcfSystemPropertyParser_BadCustomSoapHeader"), new object[2] { soapHeaderTypePropertyName, text }), inner3);
				}
				catch (ArgumentException inner4)
				{
					throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_WcfSystemPropertyParser_BadCustomSoapHeader"), new object[2] { soapHeaderTypePropertyName, text }), inner4);
				}
				if (!type.IsSubclassOf(typeof(MessageHeader)))
				{
					throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_WcfSystemPropertyParser_IncorrectMessageHeaderExtendedType"), new object[3]
					{
						soapHeaderTypePropertyName,
						type,
						typeof(MessageHeader)
					}));
				}
				return type;
			}
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_WcfSystemPropertyParser_InvalidSoapHeaderPropertyValue"), new object[1] { soapHeaderTypePropertyName }));
		}
		return null;
	}

	internal static Type GetType(INamedPropertyDictionary properties, string propertyName)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (string.IsNullOrEmpty(propertyName))
		{
			throw new ArgumentNullException("propertyName");
		}
		object obj = properties[propertyName];
		if (obj is string typeName)
		{
			try
			{
				return Type.GetType(typeName, throwOnError: true);
			}
			catch (TypeLoadException ex)
			{
				ULS.SendTraceTag(1630893164u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, ex.ToString());
				ULS.SendExceptionTag(1630893165u, ULSCat.msoulscat_SPS_BusinessData, ex);
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs4"), new object[2] { propertyName, obj }));
			}
			catch (FileNotFoundException ex2)
			{
				ULS.SendTraceTag(1630893166u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, ex2.ToString());
				ULS.SendExceptionTag(1630893167u, ULSCat.msoulscat_SPS_BusinessData, ex2);
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs4"), new object[2] { propertyName, obj }));
			}
			catch (FileLoadException ex3)
			{
				ULS.SendTraceTag(1630893168u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, ex3.ToString());
				ULS.SendExceptionTag(1630893169u, ULSCat.msoulscat_SPS_BusinessData, ex3);
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs4"), new object[2] { propertyName, obj }));
			}
			catch (BadImageFormatException ex4)
			{
				ULS.SendTraceTag(1630893170u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, ex4.ToString());
				ULS.SendExceptionTag(1630893171u, ULSCat.msoulscat_SPS_BusinessData, ex4);
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs4"), new object[2] { propertyName, obj }));
			}
			catch (ArgumentException ex5)
			{
				ULS.SendTraceTag(1630893172u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, ex5.ToString());
				ULS.SendExceptionTag(1630893173u, ULSCat.msoulscat_SPS_BusinessData, ex5);
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs4"), new object[2] { propertyName, obj }));
			}
		}
		ULS.SendTraceTag(1630893174u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Property " + propertyName + " was not a string");
		throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs4"), new object[2] { propertyName, obj }));
	}

	internal static FieldInfo GetField(INamedPropertyDictionary properties, string propertyName, Type type)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (string.IsNullOrEmpty(propertyName))
		{
			throw new ArgumentNullException("propertyName");
		}
		if (type == null)
		{
			throw new ArgumentNullException("type");
		}
		object obj = properties[propertyName];
		if (obj is string text)
		{
			FieldInfo field = type.GetField(text);
			if (field != null)
			{
				return field;
			}
			ULS.SendTraceTag(1630893175u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, string.Concat("Did not find field '", text, "' in type '", type, "'"));
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs4"), new object[2] { propertyName, obj }));
		}
		ULS.SendTraceTag(1630893176u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Property " + propertyName + " was not a string");
		ULS.SendTraceTag(1630893177u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "");
		throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs4"), new object[2] { propertyName, obj }));
	}

	internal static string GetString(INamedPropertyDictionary properties, string propertyName)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (string.IsNullOrEmpty(propertyName))
		{
			throw new ArgumentNullException("propertyName");
		}
		object obj = properties[propertyName];
		if (obj is string result)
		{
			return result;
		}
		throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs4"), new object[2] { propertyName, obj }));
	}

	internal static bool GetBoolean(INamedPropertyDictionary properties, string propertyName, bool defaultValue)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (string.IsNullOrEmpty(propertyName))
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
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs1"), new object[2] { propertyName, obj }));
			}
		}
		return result;
	}

	internal static bool IsIgnoreCertificateErrors(INamedPropertyDictionary lobSystemProperties)
	{
		if (lobSystemProperties == null)
		{
			throw new ArgumentNullException("lobSystemProperties");
		}
		string text = "IgnoreCertificateErrors";
		bool result = false;
		if (lobSystemProperties.ContainsKey(text))
		{
			object obj = lobSystemProperties[text];
			try
			{
				result = (bool)obj;
			}
			catch (InvalidCastException)
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs1"), new object[2] { text, obj }));
			}
		}
		return result;
	}

	private static Type GetWcfClientBaseTypeInternal(string clientBaseTypePropertyName, INamedPropertyDictionary lobSystemProperties, Assembly assembly)
	{
		if (lobSystemProperties == null)
		{
			throw new ArgumentNullException("lobSystemProperties");
		}
		if (string.IsNullOrEmpty(clientBaseTypePropertyName))
		{
			throw new ArgumentNullException("clientBaseTypePropertyName");
		}
		string text = null;
		Type type = null;
		if (lobSystemProperties.ContainsKey(clientBaseTypePropertyName))
		{
			object obj = lobSystemProperties[clientBaseTypePropertyName];
			if (!(obj is string text2))
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs7"), new object[2] { "WebServiceProxyType", obj }));
			}
			text = text2.Trim();
			try
			{
				type = ((!(assembly == null)) ? assembly.GetType(text, throwOnError: true) : Type.GetType(text, throwOnError: true));
			}
			catch (TypeLoadException inner)
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs6"), new object[1] { obj }), inner);
			}
			catch (FileNotFoundException inner2)
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs6"), new object[1] { obj }), inner2);
			}
			catch (FileLoadException inner3)
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs6"), new object[1] { obj }), inner3);
			}
			catch (ArgumentException inner4)
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs6"), new object[1] { obj }), inner4);
			}
			Type baseType = type.BaseType;
			if (!baseType.IsGenericType || (baseType.GetGenericTypeDefinition() != typeof(ClientBase<>) && baseType.GetGenericTypeDefinition() != typeof(BdcClientBase<>)))
			{
				ULS.SendTraceTag(1630893160u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, string.Concat("Clientbase type was not of type '", typeof(ClientBase<>), "'"));
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemPropertyParser_cs8"), new object[1] { type }));
			}
		}
		return type;
	}
}
