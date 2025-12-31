using System;
using System.Globalization;
using System.Net;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Permissions;
using System.Threading;
using System.Web.Services.Protocols;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.SystemSpecific;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.SystemSpecific.WebService;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific;

internal class BdcSoapClientProtocolExtension : IBdcSoapHttpClientProtocolExtension
{
	private BdcSoapHttpClientProtocol service;

	private static EnvironmentPermission environmentPermission;

	private static object syncRoot;

	private static MethodInfo InvokeMethodInfo;

	private static MethodInfo BeginInvokeMethodInfo;

	private static MethodInfo EndInvokeMethodInfo;

	private static MethodInfo InvokeAsyncWithoutUserStateMethodInfo;

	private static MethodInfo InvokeAsyncWithUserStateMethodInfo;

	static BdcSoapClientProtocolExtension()
	{
		environmentPermission = new EnvironmentPermission(PermissionState.Unrestricted);
		syncRoot = new object();
		BdcSoapHttpClientProtocol.ExtensionType = typeof(BdcSoapClientProtocolExtension);
		BdcSoapHttpClientProtocol.ThrottledWebResponseType = typeof(ThrottledWebResponse);
	}

	public BdcSoapClientProtocolExtension(BdcSoapHttpClientProtocol service)
	{
		if (service == null)
		{
			throw new ArgumentNullException("service");
		}
		if (InvokeMethodInfo == null || BeginInvokeMethodInfo == null || EndInvokeMethodInfo == null || InvokeAsyncWithoutUserStateMethodInfo == null || InvokeAsyncWithUserStateMethodInfo == null)
		{
			lock (syncRoot)
			{
				if (InvokeMethodInfo == null)
				{
					InvokeMethodInfo = typeof(SoapHttpClientProtocol).GetMethod("Invoke", BindingFlags.Instance | BindingFlags.NonPublic);
				}
				if (BeginInvokeMethodInfo == null)
				{
					BeginInvokeMethodInfo = typeof(SoapHttpClientProtocol).GetMethod("BeginInvoke", BindingFlags.Instance | BindingFlags.NonPublic);
				}
				if (EndInvokeMethodInfo == null)
				{
					EndInvokeMethodInfo = typeof(SoapHttpClientProtocol).GetMethod("EndInvoke", BindingFlags.Instance | BindingFlags.NonPublic);
				}
				if (InvokeAsyncWithoutUserStateMethodInfo == null)
				{
					InvokeAsyncWithoutUserStateMethodInfo = typeof(SoapHttpClientProtocol).GetMethod("InvokeAsync", BindingFlags.Instance | BindingFlags.NonPublic, null, new Type[3]
					{
						typeof(string),
						typeof(object[]),
						typeof(SendOrPostCallback)
					}, null);
				}
				if (InvokeAsyncWithUserStateMethodInfo == null)
				{
					InvokeAsyncWithUserStateMethodInfo = typeof(SoapHttpClientProtocol).GetMethod("InvokeAsync", BindingFlags.Instance | BindingFlags.NonPublic, null, new Type[4]
					{
						typeof(string),
						typeof(object[]),
						typeof(SendOrPostCallback),
						typeof(object)
					}, null);
				}
			}
		}
		this.service = service;
		if (service.LobSystemInstance != null)
		{
			SetConnection(service.LobSystemInstance);
		}
	}

	[ReflectionPermission(SecurityAction.Assert, MemberAccess = true, RestrictedMemberAccess = true)]
	[SecurityPermission(SecurityAction.Assert, ControlEvidence = true, ControlPolicy = true, UnmanagedCode = true)]
	public object[] Invoke(string methodName, object[] parameters)
	{
		if (methodName == null)
		{
			throw new ArgumentNullException(methodName);
		}
		object[] parameters2 = new object[2] { methodName, parameters };
		try
		{
			return (object[])InvokeMethodInfo.Invoke(service, parameters2);
		}
		catch (TargetInvocationException ex)
		{
			if (ex.InnerException is InvalidOperationException && ex.InnerException.InnerException != null && ex.InnerException.InnerException is BdcException)
			{
				throw ex.InnerException.InnerException;
			}
			throw ex.InnerException;
		}
	}

	public IAsyncResult BeginInvoke(string methodName, object[] parameters, AsyncCallback callback, object asyncState)
	{
		if (methodName == null)
		{
			throw new ArgumentNullException(methodName);
		}
		object[] parameters2 = new object[4] { methodName, parameters, callback, asyncState };
		return (IAsyncResult)BeginInvokeMethodInfo.Invoke(service, parameters2);
	}

	public object[] EndInvoke(IAsyncResult asyncResult)
	{
		object[] parameters = new object[1] { asyncResult };
		return (object[])EndInvokeMethodInfo.Invoke(service, parameters);
	}

	public void InvokeAsync(string methodName, object[] parameters, SendOrPostCallback callback)
	{
		if (methodName == null)
		{
			throw new ArgumentNullException(methodName);
		}
		object[] parameters2 = new object[3] { methodName, parameters, callback };
		InvokeAsyncWithoutUserStateMethodInfo.Invoke(service, parameters2);
	}

	public void InvokeAsync(string methodName, object[] parameters, SendOrPostCallback callback, object userState)
	{
		if (methodName == null)
		{
			throw new ArgumentNullException(methodName);
		}
		object[] parameters2 = new object[4] { methodName, parameters, callback, userState };
		InvokeAsyncWithUserStateMethodInfo.Invoke(service, parameters2);
	}

	private void SetConnection(ILobSystemInstance lobSystemInstance)
	{
		INamedPropertyDictionary properties = lobSystemInstance.GetProperties();
		HttpAuthenticationMode webServiceAuthenticationMode = GetWebServiceAuthenticationMode(properties);
		ULS.SendTraceTag(1651126902u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Using WebService Authentication Mode : {0}", webServiceAuthenticationMode);
		ISecureStoreProvider secureStoreProvider = null;
		string text = null;
		if (webServiceAuthenticationMode.Equals(HttpAuthenticationMode.Credentials) || webServiceAuthenticationMode.Equals(HttpAuthenticationMode.WindowsCredentials))
		{
			secureStoreProvider = GetSsoProvider(properties);
			ULS.SendTraceTag(1651126903u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Using SsoProvider : {0}", secureStoreProvider);
			text = GetSsoApplicationId(properties);
			ULS.SendTraceTag(1651126904u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Using SsoApplicationId : {0}", text);
		}
		if (webServiceAuthenticationMode.Equals(HttpAuthenticationMode.Credentials) || webServiceAuthenticationMode.Equals(HttpAuthenticationMode.WindowsCredentials))
		{
			ULS.SendTraceTag(1651126905u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Getting credentials from SsoProvider for the application id.");
			string text2 = "";
			string text3 = "";
			using (new SPMonitoredScope("BdcSoapClientProtocolExtension.SetConnection: ssoProvider.GetRestrictedCredentials: ssoProviderType : " + secureStoreProvider.GetType()))
			{
				using SecureStoreCredentialCollection secureStoreCredentialCollection = secureStoreProvider.GetRestrictedCredentials(text);
				SecureString secureString = null;
				SecureString secureString2 = null;
				if (secureStoreCredentialCollection != null)
				{
					foreach (ISecureStoreCredential item in secureStoreCredentialCollection)
					{
						if (item == null)
						{
							continue;
						}
						switch (item.CredentialType)
						{
						case SecureStoreCredentialType.UserName:
						case SecureStoreCredentialType.WindowsUserName:
							if (secureString == null)
							{
								secureString = item.Credential;
							}
							break;
						case SecureStoreCredentialType.Password:
						case SecureStoreCredentialType.WindowsPassword:
							if (secureString2 == null)
							{
								secureString2 = item.Credential;
							}
							break;
						}
						if (secureString2 != null && secureString != null)
						{
							break;
						}
					}
				}
				else
				{
					ULS.SendTraceTag(1651126906u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "No credentials found for the application id in SSO provider.");
				}
				if (secureString == null || secureString2 == null)
				{
					throw new FormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_WebServiceConnectionManager_SsoUsernameOrPwdNull")));
				}
				IntPtr ptr = (IntPtr)0;
				try
				{
					ptr = Marshal.SecureStringToBSTR(secureString);
					text2 = Marshal.PtrToStringBSTR(ptr);
				}
				finally
				{
					Marshal.FreeBSTR(ptr);
				}
				try
				{
					ptr = Marshal.SecureStringToBSTR(secureString2);
					text3 = Marshal.PtrToStringBSTR(ptr);
				}
				finally
				{
					Marshal.FreeBSTR(ptr);
				}
			}
			if (text2 == null || text3 == null)
			{
				throw new FormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_WebServiceConnectionManager_SsoUsernameOrPwdNull")));
			}
			if (webServiceAuthenticationMode.Equals(HttpAuthenticationMode.WindowsCredentials))
			{
				string[] array = text2.Split(new char[1] { '\\' }, StringSplitOptions.RemoveEmptyEntries);
				string userName = array[1].Trim();
				string domain = array[0].Trim();
				service.Credentials = new NetworkCredential(userName, text3, domain);
				ULS.SendTraceTag(963076920u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Setting Windows credentials obtained from SSO on super proxy");
			}
			else
			{
				service.Credentials = new NetworkCredential(text2, text3);
				ULS.SendTraceTag(963076921u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Setting Non Windows credentials obtained from SSO on super Proxy");
			}
		}
		else
		{
			environmentPermission.Assert();
			try
			{
				service.Credentials = CredentialCache.DefaultNetworkCredentials;
			}
			finally
			{
				CodeAccessPermission.RevertAssert();
			}
			ULS.SendTraceTag(963076961u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Setting Default credentials on WebService Proxy");
		}
		Uri uri = null;
		if (properties.ContainsKey("WebServiceUrlOverride"))
		{
			uri = WebServiceSystemPropertyParser.GetUri(properties, "WebServiceUrlOverride");
		}
		if (uri != null)
		{
			service.Url = uri.ToString();
		}
		int? num = null;
		num = GetDynamicProxyTimeout(properties);
		if (num.HasValue)
		{
			service.Timeout = num.Value;
		}
	}

	protected HttpAuthenticationMode GetWebServiceAuthenticationMode(INamedPropertyDictionary lobSystemInstanceProperties)
	{
		if (lobSystemInstanceProperties == null)
		{
			throw new ArgumentNullException("lobSystemInstanceProperties");
		}
		return WebServiceSystemPropertyParser.GetHttpAuthenticationMode(lobSystemInstanceProperties, "WebServiceAuthenticationMode");
	}

	protected string GetSsoApplicationId(INamedPropertyDictionary lobSystemInstanceProperties)
	{
		if (lobSystemInstanceProperties == null)
		{
			throw new ArgumentNullException("lobSystemInstanceProperties");
		}
		return LobSystemInstancePropertyParser.GetSsoApplicationId(lobSystemInstanceProperties, "WebServiceSsoApplicationId");
	}

	protected ISecureStoreProvider GetSsoProvider(INamedPropertyDictionary lobSystemInstanceProperties)
	{
		if (lobSystemInstanceProperties == null)
		{
			throw new ArgumentNullException("lobSystemInstanceProperties");
		}
		if (lobSystemInstanceProperties.ContainsKey("SsoProviderImplementation"))
		{
			if (!lobSystemInstanceProperties.ContainsKey("WebServiceSsoApplicationId"))
			{
				throw new MissingMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_WebServiceConnectionManager_SsoAppIdMissing"), new object[1] { "WebServiceSsoApplicationId" }));
			}
			return LobSystemInstancePropertyParser.GetSsoProvider(lobSystemInstanceProperties, "SsoProviderImplementation");
		}
		throw new MissingMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_WebServiceConnectionManager_SsoAppIdMissing"), new object[1] { "SsoProviderImplementation" }));
	}

	protected int? GetDynamicProxyTimeout(INamedPropertyDictionary lobSystemInstanceProperties)
	{
		if (lobSystemInstanceProperties == null)
		{
			throw new ArgumentNullException("lobSystemInstanceProperties");
		}
		int? result = null;
		if (lobSystemInstanceProperties.ContainsKey("WebServiceProxyTimeout"))
		{
			object value = lobSystemInstanceProperties["WebServiceProxyTimeout"];
			try
			{
				return Convert.ToInt32(value);
			}
			catch (OverflowException inner)
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceConnectionManager_cs2"), new object[1] { "WebServiceProxyTimeout" }), inner);
			}
			catch (FormatException inner2)
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceConnectionManager_cs2"), new object[1] { "WebServiceProxyTimeout" }), inner2);
			}
		}
		return result;
	}

	private static void GetSsoApplicationCredentials(ISecureStoreProvider ssoProvider, string ssoAppId, bool ouputSecure, out SecureString secureUsername, out SecureString securePassword, out string clearTextUserName, out string clearTextPassword)
	{
		secureUsername = null;
		securePassword = null;
		clearTextUserName = null;
		clearTextPassword = null;
		using (new SPMonitoredScope("BdcSoapClientProtocolExtension.GetSsoApplicationCredentials: ssoProvider.GetRestrictedCredentials: ssoProviderType : " + ssoProvider.GetType()))
		{
			using SecureStoreCredentialCollection secureStoreCredentialCollection = ssoProvider.GetRestrictedCredentials(ssoAppId);
			SecureString secureString = null;
			SecureString secureString2 = null;
			foreach (ISecureStoreCredential item in secureStoreCredentialCollection)
			{
				switch (item.CredentialType)
				{
				case SecureStoreCredentialType.UserName:
				case SecureStoreCredentialType.WindowsUserName:
					if (secureString == null)
					{
						secureString = item.Credential;
					}
					break;
				case SecureStoreCredentialType.Password:
				case SecureStoreCredentialType.WindowsPassword:
					if (secureString2 == null)
					{
						secureString2 = item.Credential;
					}
					break;
				}
				if (secureString2 != null && secureString != null)
				{
					break;
				}
			}
			if (secureString == null || secureString2 == null)
			{
				return;
			}
			if (!ouputSecure)
			{
				IntPtr ptr = (IntPtr)0;
				try
				{
					ptr = Marshal.SecureStringToBSTR(secureString);
					clearTextUserName = Marshal.PtrToStringBSTR(ptr);
				}
				finally
				{
					Marshal.FreeBSTR(ptr);
				}
				try
				{
					ptr = Marshal.SecureStringToBSTR(secureString2);
					clearTextPassword = Marshal.PtrToStringBSTR(ptr);
					return;
				}
				finally
				{
					Marshal.FreeBSTR(ptr);
				}
			}
			secureUsername = secureString.Copy();
			securePassword = secureString2.Copy();
		}
	}

	internal static void GetWsdlFetchSsoApplicationCredentials(INamedPropertyDictionary lobSystemProperties, out string username, out string password)
	{
		SecureString secureUsername = null;
		SecureString securePassword = null;
		string ssoApplicationId = LobSystemInstancePropertyParser.GetSsoApplicationId(lobSystemProperties, "WsdlFetchSsoApplicationId");
		ISecureStoreProvider ssoProvider = LobSystemInstancePropertyParser.GetSsoProvider(lobSystemProperties, "WsdlFetchSsoProviderImplementation");
		GetSsoApplicationCredentials(ssoProvider, ssoApplicationId, ouputSecure: false, out secureUsername, out securePassword, out username, out password);
		if (username == null || password == null)
		{
			throw new FormatException(Resources.ResourceManager.GetString("ApplicationRegistry_WcfConnectionManager_SsoUsernameOrPwdNull"));
		}
	}

	internal static void GetSecondarySsoApplicationCredentials(INamedPropertyDictionary lobSystemInstanceProperties, out SecureString secureUserName, out SecureString securePassword)
	{
		string clearTextUserName = null;
		string clearTextPassword = null;
		string ssoApplicationId = LobSystemInstancePropertyParser.GetSsoApplicationId(lobSystemInstanceProperties, "SecondarySsoApplicationId");
		ISecureStoreProvider ssoProvider = LobSystemInstancePropertyParser.GetSsoProvider(lobSystemInstanceProperties, "SsoProviderImplementation");
		GetSsoApplicationCredentials(ssoProvider, ssoApplicationId, ouputSecure: true, out secureUserName, out securePassword, out clearTextUserName, out clearTextPassword);
		if (secureUserName == null || securePassword == null)
		{
			throw new FormatException(Resources.ResourceManager.GetString("ApplicationRegistry_WcfConnectionManager_SsoUsernameOrPwdNull"));
		}
	}

	internal static void GetSsoApplicationCredentials(ISecureStoreProvider ssoProvider, string ssoAppId, out string username, out string password)
	{
		SecureString secureUsername = null;
		SecureString securePassword = null;
		GetSsoApplicationCredentials(ssoProvider, ssoAppId, ouputSecure: false, out secureUsername, out securePassword, out username, out password);
	}

	internal static void GetSsoApplicationCredentials(ISecureStoreProvider ssoProvider, string ssoAppId, out SecureString username, out SecureString password)
	{
		string clearTextUserName = null;
		string clearTextPassword = null;
		GetSsoApplicationCredentials(ssoProvider, ssoAppId, ouputSecure: true, out username, out password, out clearTextUserName, out clearTextPassword);
	}
}
