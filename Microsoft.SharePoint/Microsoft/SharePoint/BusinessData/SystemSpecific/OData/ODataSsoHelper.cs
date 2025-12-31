using System;
using System.Net;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.AccessControl;
using System.Security.Cryptography.X509Certificates;
using System.Security.Principal;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.OData;

internal sealed class ODataSsoHelper
{
	public static ISecureStoreProvider GetSsoProvider(INamedPropertyDictionary namedProperties)
	{
		string ssoProviderTypeName = LobSystemInstancePropertyParser.GetSsoProviderTypeName(namedProperties, "SsoProviderImplementation");
		return GetSsoProvider(ssoProviderTypeName);
	}

	public static ISecureStoreProvider GetSsoProvider(string ssoProviderType)
	{
		return LobSystemInstancePropertyParser.GetSsoProvider(ssoProviderType);
	}

	public static SecureStoreCredentialCollection GetSecureStoreCredentials(ISecureStoreProvider ssoProvider, string ssoApplicationId)
	{
		SecureStoreCredentialCollection secureStoreCredentialCollection = null;
		using (new SPMonitoredScope(true, "ODataSsoHelper.GetCredentialDetails: ssoProvider.GetRestrictedCredentials: ssoProviderType : " + ssoProvider.GetType(), TraceSeverity.Verbose, new SPExecutionTimeCounter(1000u)))
		{
			return ssoProvider.GetRestrictedCredentials(ssoApplicationId);
		}
	}

	public static void GetCredentialDetails(SecureStoreCredentialCollection secureStoreCredentials, out string username, out string password)
	{
		username = string.Empty;
		password = null;
		SecureString inputString = null;
		SecureString inputString2 = null;
		foreach (ISecureStoreCredential secureStoreCredential in secureStoreCredentials)
		{
			switch (secureStoreCredential.CredentialType)
			{
			case SecureStoreCredentialType.UserName:
			case SecureStoreCredentialType.WindowsUserName:
				inputString = secureStoreCredential.Credential;
				break;
			case SecureStoreCredentialType.Password:
			case SecureStoreCredentialType.WindowsPassword:
				inputString2 = secureStoreCredential.Credential;
				break;
			}
		}
		username = SecureStringToString(inputString);
		password = SecureStringToString(inputString2);
	}

	private static string SecureStringToString(SecureString inputString)
	{
		string result = string.Empty;
		IntPtr ptr = IntPtr.Zero;
		if (inputString != null)
		{
			try
			{
				ptr = Marshal.SecureStringToBSTR(inputString);
				result = Marshal.PtrToStringBSTR(ptr);
			}
			finally
			{
				Marshal.FreeBSTR(ptr);
			}
		}
		return result;
	}

	public static void GetCertificateCredentialDetails(SecureStoreCredentialCollection secureStoreCredentials, out X509Certificate2 certificate)
	{
		certificate = null;
		SecureString secureString = null;
		SecureString secureString2 = null;
		foreach (ISecureStoreCredential secureStoreCredential in secureStoreCredentials)
		{
			switch (secureStoreCredential.CredentialType)
			{
			case SecureStoreCredentialType.Certificate:
				secureString = secureStoreCredential.Credential;
				break;
			case SecureStoreCredentialType.CertificatePassword:
				secureString2 = secureStoreCredential.Credential;
				break;
			}
		}
		if (secureString != null)
		{
			if (secureString2 != null)
			{
				certificate = SecureStoreCertificateHelper.ToCertificate(secureString, secureString2, X509KeyStorageFlags.MachineKeySet | X509KeyStorageFlags.Exportable | X509KeyStorageFlags.PersistKeySet);
			}
			else
			{
				certificate = SecureStoreCertificateHelper.ToCertificate(secureString);
			}
			if (certificate != null && certificate.HasPrivateKey)
			{
				SetCertificateSecurity(certificate);
			}
		}
	}

	public static NetworkCredential GetCredentials(ODataAuthenticationMode authenticationMode, string username, string password)
	{
		NetworkCredential result = CredentialCache.DefaultNetworkCredentials;
		if (authenticationMode.Equals(ODataAuthenticationMode.Credentials) || authenticationMode.Equals(ODataAuthenticationMode.WindowsCredentials) || authenticationMode.Equals(ODataAuthenticationMode.DigestCredentials))
		{
			if (string.IsNullOrWhiteSpace(username) || string.IsNullOrWhiteSpace(password))
			{
				throw new FormatException(Resources.ResourceManager.GetString("ApplicationRegistry_ODataConnectionManager_SsoUsernameOrPwdNull"));
			}
			if (authenticationMode == ODataAuthenticationMode.Credentials)
			{
				result = new NetworkCredential(username, password);
			}
			else
			{
				string[] array = username.Split(new char[1] { '\\' }, StringSplitOptions.RemoveEmptyEntries);
				if (array.Length < 2)
				{
					throw new FormatException(Resources.ResourceManager.GetString("ApplicationRegistry_ODataConnectionManager_BadSsoUsernameCredential"));
				}
				string userName = array[1].Trim();
				string domain = array[0].Trim();
				result = ((authenticationMode != ODataAuthenticationMode.DigestCredentials) ? new NetworkCredential(userName, password, domain) : new NetworkCredential(username, password, domain));
			}
		}
		return result;
	}

	private static void SetCertificateSecurity(X509Certificate2 certificate)
	{
		CryptoKeySecurity cryptoKeySecurity = new CryptoKeySecurity();
		cryptoKeySecurity.AddAccessRule(new CryptoKeyAccessRule(new SecurityIdentifier(WellKnownSidType.LocalSystemSid, null), CryptoKeyRights.FullControl, AccessControlType.Allow));
		cryptoKeySecurity.AddAccessRule(new CryptoKeyAccessRule(new SecurityIdentifier(WellKnownSidType.BuiltinAdministratorsSid, null), CryptoKeyRights.FullControl, AccessControlType.Allow));
		cryptoKeySecurity.AddAccessRule(new CryptoKeyAccessRule(new NTAccount(SPConstants.WorkerProcessGroupName), CryptoKeyRights.FullControl, AccessControlType.Allow));
		cryptoKeySecurity.AddAccessRule(new CryptoKeyAccessRule(new SecurityIdentifier(WellKnownSidType.NetworkServiceSid, null), CryptoKeyRights.FullControl, AccessControlType.Allow));
		CertificateManager.SetKeyContainerSecurity(certificate, cryptoKeySecurity);
	}
}
