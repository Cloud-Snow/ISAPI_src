using System;
using System.Globalization;
using System.IO;
using System.Reflection;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.BusinessData.Infrastructure;

internal static class LobSystemInstancePropertyParser
{
	internal static string GetSsoProviderTypeName(INamedPropertyDictionary lobSystemInstanceProperties, string ssoProviderImplementationPropertyName)
	{
		if (lobSystemInstanceProperties == null)
		{
			throw new ArgumentNullException("lobSystemInstanceProperties");
		}
		if (lobSystemInstanceProperties.ContainsKey(ssoProviderImplementationPropertyName))
		{
			if (lobSystemInstanceProperties[ssoProviderImplementationPropertyName] is string text)
			{
				return text.Trim();
			}
			throw new InvalidMetadataPropertyException(ssoProviderImplementationPropertyName, Resources.ResourceManager.GetString("ApplicationRegistry_MetadataException_Unknown"), typeof(ILobSystemInstance), ExceptionHelper.Instance);
		}
		throw new MissingMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemInstancePropertyParser_MissingProperty"), new object[1] { ssoProviderImplementationPropertyName }));
	}

	internal static ISecureStoreProvider GetSsoProvider(string ssoProviderTypeName)
	{
		if (string.IsNullOrEmpty(ssoProviderTypeName))
		{
			throw new InvalidMetadataPropertyException(Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemInstancePropertyParser_BadSsoProviderName"));
		}
		Type type = null;
		try
		{
			type = Type.GetType(ssoProviderTypeName.Trim(), throwOnError: true);
		}
		catch (TypeLoadException inner)
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemInstancePropertyParser_BadSsoProviderName"), new object[1] { ssoProviderTypeName }), inner);
		}
		catch (FileNotFoundException inner2)
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemInstancePropertyParser_BadSsoProviderName"), new object[1] { ssoProviderTypeName }), inner2);
		}
		catch (FileLoadException inner3)
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemInstancePropertyParser_BadSsoProviderName"), new object[1] { ssoProviderTypeName }), inner3);
		}
		catch (ArgumentException inner4)
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemInstancePropertyParser_BadSsoProviderName"), new object[1] { ssoProviderTypeName }), inner4);
		}
		ISecureStoreProvider secureStoreProvider = null;
		try
		{
			using (new SPMonitoredScope("WindowsAuthenticator.GetSsoProvider: Create SSO Provider: ssoProviderType : " + type))
			{
				return (ISecureStoreProvider)Activator.CreateInstance(type);
			}
		}
		catch (InvalidCastException inner5)
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemInstancePropertyParser_SsoProviderNotISsoProvider"), new object[1] { ssoProviderTypeName }), inner5);
		}
		catch (MissingMethodException inner6)
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemInstancePropertyParser_SsoProviderNotISsoProvider"), new object[1] { ssoProviderTypeName }), inner6);
		}
		catch (TargetInvocationException ex)
		{
			ULS.SendTraceTag(1667315764u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Error while instantiating SSO Provider Type: " + type.AssemblyQualifiedName);
			Exception ex2 = ex;
			int num = 1;
			while (ex2 != null)
			{
				ULS.SendTraceTag(1667315765u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Inner exception " + num + ": ");
				ULS.SendTraceTag(1667315766u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, ex2.ToString());
				ex2 = ex2.InnerException;
				num++;
			}
			throw ex.InnerException;
		}
	}

	internal static ISecureStoreProvider GetSsoProvider(INamedPropertyDictionary lobSystemInstanceProperties, string ssoProviderImplementationPropertyName)
	{
		if (lobSystemInstanceProperties == null)
		{
			throw new ArgumentNullException("lobSystemInstanceProperties");
		}
		string ssoProviderTypeName = GetSsoProviderTypeName(lobSystemInstanceProperties, ssoProviderImplementationPropertyName);
		return GetSsoProvider(ssoProviderTypeName);
	}

	internal static string GetSsoApplicationId(INamedPropertyDictionary lobSystemInstanceProperties, string ssoApplicationIdPropertyName)
	{
		if (lobSystemInstanceProperties == null)
		{
			throw new ArgumentNullException("lobSystemInstanceProperties");
		}
		string text = null;
		if (lobSystemInstanceProperties.ContainsKey(ssoApplicationIdPropertyName))
		{
			if (lobSystemInstanceProperties[ssoApplicationIdPropertyName] is string text2)
			{
				return text2.Trim();
			}
			throw new InvalidMetadataPropertyException(ssoApplicationIdPropertyName, Resources.ResourceManager.GetString("ApplicationRegistry_MetadataException_Unknown"), typeof(ILobSystemInstance), ExceptionHelper.Instance);
		}
		throw new MissingMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemInstancePropertyParser_MissingProperty"), new object[1] { ssoApplicationIdPropertyName }));
	}
}
