using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Security.Cryptography.X509Certificates;
using System.Security.Principal;
using System.Threading;
using System.Web;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.BusinessData.SystemSpecific.OData;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.OData;

internal static class ODataHybridHelper
{
	public static Stream InvokeODataService(Stream inputStream)
	{
		HttpRequest request = HttpContext.Current.Request;
		NameValueCollection headers = request.Headers;
		CultureInfo oldCulture = SwitchCulture(headers);
		Guid spoCorrelationId = GetSpoCorrelationId();
		string spoLobId = GetSpoLobId();
		try
		{
			ULS.SendTraceTag(2119685u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper::InvokeODataService Enter. SPO CorrelationId - {0}", spoCorrelationId.ToString());
			Stream result = null;
			using (new SPMonitoredScope(true, "ODataHybridHelper.InvokeODataService - Executing OData Service from On-Prem.", TraceSeverity.Verbose, new SPExecutionTimeCounter(1000u)))
			{
				SPCertificateValidator.SetServicePointManagerCertificateValidationPolicy();
				ODataHybridHeaderProcessor.ValidateODataHeaders(headers);
				ODataHybridHeaderProcessor.GetODataServiceInfo(headers, out var odataUrl, out var httpMethod, out var authMode, out var ssoApplId, out var ssoProviderImplId);
				ULS.SendTraceTag(2119686u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper::InvokeODataService. Service Uri - {0}. SPO CorrelationId - {1}.", odataUrl, spoCorrelationId.ToString());
				ULS.SendTraceTag(2119687u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper::InvokeODataService. Http Method - {0}. SPO CorrelationId - {1}.", httpMethod, spoCorrelationId.ToString());
				ULS.SendTraceTag(2119688u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper::InvokeODataService. AuthenticationMode - {0}. SPO CorrelationId - {1}.", authMode, spoCorrelationId.ToString());
				HttpWebRequest httpWebRequest = WebRequest.Create(odataUrl) as HttpWebRequest;
				httpWebRequest.UserAgent = "Microsoft.Sharepoint";
				httpWebRequest.Method = httpMethod;
				IDictionary<string, string> oDataRequestHeaders = ODataHybridHeaderProcessor.GetODataRequestHeaders(headers);
				SetRequestHeaders(httpWebRequest, oDataRequestHeaders);
				if (httpMethod == "POST" || httpMethod == "PUT")
				{
					ULS.SendTraceTag(2119689u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper::InvokeODataService - Copying input stream to HttpWebRequest. SPO CorrelationId - {0}", spoCorrelationId.ToString());
					using Stream destination = httpWebRequest.GetRequestStream();
					inputStream.CopyTo(destination);
				}
				HttpWebResponse httpWebResponse = null;
				if (authMode == ODataAuthenticationMode.PassThrough)
				{
					httpWebResponse = ExecuteThroughC2WTS(httpWebRequest, spoLobId, authMode, spoCorrelationId);
				}
				else
				{
					try
					{
						SetRequestAuthentication(httpWebRequest, authMode, ssoApplId, ssoProviderImplId, spoCorrelationId);
						httpWebResponse = ExecuteRequest(httpWebRequest, spoLobId, authMode, spoCorrelationId);
					}
					catch (ODataHybridException ex)
					{
						if (ex.StatusCode == HttpStatusCode.Unauthorized && !string.IsNullOrEmpty(ssoApplId) && !string.IsNullOrEmpty(ssoProviderImplId))
						{
							SetCredentialsUriHeader(ssoApplId, ssoProviderImplId, spoCorrelationId);
						}
						throw;
					}
				}
				using (new SPMonitoredScope(true, "ODataHybridHelper.InvokeODataService - Returning OData Response Stream", TraceSeverity.Verbose, new SPExecutionTimeCounter(1000u)))
				{
					if (httpWebResponse != null)
					{
						ODataHybridHeaderProcessor.SetODataResponseHeaders(httpWebResponse.Headers);
						result = httpWebResponse.GetResponseStream();
					}
				}
				ULS.SendTraceTag(2119690u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper::InvokeODataService Exit. SPO CorrelationId - {0}", spoCorrelationId.ToString());
				return result;
			}
		}
		catch (Exception ex2)
		{
			if (ex2 is ODataHybridException)
			{
				throw;
			}
			throw new ODataHybridException(ex2);
		}
		finally
		{
			RestoreCulture(oldCulture);
		}
	}

	private static HttpWebResponse ExecuteThroughC2WTS(HttpWebRequest webRequest, string uniqueLobId, ODataAuthenticationMode authenticationMode, Guid correlationId)
	{
		ULS.SendTraceTag(2119691u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - ExecuteThroughC2WTS - Enter. SPO CorrelationId - {0}.", correlationId.ToString());
		HttpWebResponse result = null;
		WindowsIdentity windowsIdentity = null;
		using (new SPMonitoredScope(true, "ODataHybridHelper.ExecuteThroughC2WTS - Getting the Claims to Windows Token from C2WTS Service.", TraceSeverity.Verbose, new SPExecutionTimeCounter(1000u)))
		{
			try
			{
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					windowsIdentity = SPSecurityContext.GetWindowsIdentity();
				});
			}
			catch (Exception innerException)
			{
				string text = Resources.ResourceManager.GetString("ApplicationRegistry_ODataHybridService_C2WTSFailed");
				ULS.SendTraceTag(2119692u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "ODataHybridHelper - ExecuteThroughC2WTS - {0}. SPO CorrelationId - {1}", text, correlationId.ToString());
				throw new ODataHybridException(text, innerException);
			}
		}
		if (windowsIdentity == null)
		{
			string text2 = Resources.ResourceManager.GetString("ApplicationRegistry_ODataHybridService_C2WTSFailed");
			ULS.SendTraceTag(2119693u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "ODataHybridHelper - ExecuteThroughC2WTS - {0}. SPO CorrelationId - {1}", text2, correlationId.ToString());
			throw new ODataHybridException(text2);
		}
		try
		{
			using (windowsIdentity.Impersonate())
			{
				webRequest.Credentials = CredentialCache.DefaultNetworkCredentials;
				result = ExecuteRequest(webRequest, uniqueLobId, authenticationMode, correlationId);
			}
		}
		finally
		{
			windowsIdentity.Dispose();
		}
		ULS.SendTraceTag(2119694u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - ExecuteThroughC2WTS - Exit. SPO CorrelationId - {0}.", correlationId.ToString());
		return result;
	}

	private static HttpWebResponse ExecuteRequest(HttpWebRequest webRequest, string uniqueLobId, ODataAuthenticationMode authenticationMode, Guid correlationId)
	{
		ULS.SendTraceTag(2119695u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - ExecuteRequest - Enter. SPO CorrelationId - {0}.", correlationId.ToString());
		ODataExtensionProvider oDataExtensionProvider = GetODataExtensionProvider();
		BeforeSendRequest(oDataExtensionProvider, webRequest, correlationId);
		ODataConnectionHelper.SetConnectionGroup(webRequest, oDataExtensionProvider != null, uniqueLobId, authenticationMode);
		HttpWebResponse httpWebResponse = null;
		using (new SPMonitoredScope(true, "ODataHybridHelper.ExecuteRequest - Executing OData Service for Uri : " + webRequest.RequestUri.OriginalString, TraceSeverity.Verbose, new SPExecutionTimeCounter(1000u)))
		{
			ODataConnectionHelper.AddConnectionGroup(webRequest);
			try
			{
				httpWebResponse = webRequest.GetResponse() as HttpWebResponse;
			}
			catch (ProtocolViolationException ex)
			{
				AfterReceiveResponse(oDataExtensionProvider, httpWebResponse, correlationId);
				ULS.SendTraceTag(2119696u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Exception in invoking the OData service from On-Premise. Protocol Violation Exception : {0}. SPO CorrelationId - {1}", ex.ToString(), correlationId.ToString());
				throw new ODataHybridException(ex);
			}
			catch (WebException ex2)
			{
				ULS.SendTraceTag(2119697u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception in invoking the OData service from On-Premise. : {0}. SPO CorrelationId - {1}", ex2.ToString(), correlationId.ToString());
				HttpWebResponse httpWebResponse2 = ex2.Response as HttpWebResponse;
				AfterReceiveResponse(oDataExtensionProvider, httpWebResponse2, correlationId);
				if (httpWebResponse2 != null)
				{
					ULS.SendTraceTag(2119698u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Web Exception Status : {0}. SPO CorrelationId - {1}", httpWebResponse2.StatusCode, correlationId);
					ULS.SendTraceTag(2119699u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Web Exception Description : {0}. SPO CorrelationId - {1}", httpWebResponse2.StatusDescription, correlationId);
					string text = string.Empty;
					if (httpWebResponse2.StatusCode == HttpStatusCode.Unauthorized)
					{
						text = Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataSystemUtility_AuthenticationError");
						ULS.SendTraceTag(2119700u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception in invoking the OData service from On-Premise. {0}. {1}. SPO CorrelationId - {2}", text, ex2.ToString(), correlationId);
					}
					else if (httpWebResponse2.StatusCode == HttpStatusCode.NotFound)
					{
						text = Resources.ResourceManager.GetString("ApplicationRegistry_Exception_AbstractEntityInstance_cs2");
						ULS.SendTraceTag(2119701u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Error in invoking the OData service from On-Premise. {0}. {1}. SPO CorrelationId - {2}", text, ex2.ToString(), correlationId);
					}
					string text2 = ODataConnectionHelper.TryGetODataError(httpWebResponse2);
					if (!string.IsNullOrEmpty(text2))
					{
						string format = Resources.ResourceManager.GetString("ApplicationRegistry_MessageExternalSystem");
						string text3 = string.Format(CultureInfo.CurrentCulture, format, new object[1] { text2 });
						text = string.Format(CultureInfo.CurrentCulture, "{0} {1}", new object[2] { text, text3 });
					}
					text = (string.IsNullOrWhiteSpace(text) ? ex2.Message : text);
					ULS.SendTraceTag(2626716u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception in invoking the OData service : {0}. SPO CorrelationId - {1}", text, correlationId);
					throw new ODataHybridException(text, httpWebResponse2.StatusCode);
				}
				ULS.SendTraceTag(2119703u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception in invoking the OData service : {0}. SPO CorrelationId - {1}", ex2.ToString(), correlationId);
				throw new ODataHybridException(ex2);
			}
			catch (InvalidOperationException ex3)
			{
				AfterReceiveResponse(oDataExtensionProvider, httpWebResponse, correlationId);
				ULS.SendTraceTag(2119704u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Exception in invoking the OData service from On-Premise. : {0}. SPO CorrelationId - {1}", ex3, correlationId);
				throw new ODataHybridException(ex3);
			}
		}
		AfterReceiveResponse(oDataExtensionProvider, httpWebResponse, correlationId);
		ULS.SendTraceTag(2119705u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - ExecuteRequest - Exit. SPO CorrelationId - {0}.", correlationId.ToString());
		return httpWebResponse;
	}

	private static void BeforeSendRequest(ODataExtensionProvider provider, HttpWebRequest webRequest, Guid correlationId)
	{
		ULS.SendTraceTag(2119706u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - BeforeSendRequest - Enter. SPO CorrelationId - {0}.", correlationId.ToString());
		try
		{
			ODataConnectionHelper.BeforeSendRequest(provider, webRequest);
		}
		catch (CannotConnectException ex)
		{
			ULS.SendTraceTag(2119707u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception in invoking the ODataExtensionHandler-BeforeSendRequest from On-Premise. SPO CorrelationId - {0}", correlationId);
			ULS.SendTraceTag(1942606u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception Details : {0}", ex);
			throw new ODataHybridException(ex);
		}
		ULS.SendTraceTag(2119708u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - BeforeSendRequest - Exit. SPO CorrelationId - {0}.", correlationId.ToString());
	}

	private static void AfterReceiveResponse(ODataExtensionProvider provider, HttpWebResponse webResponse, Guid correlationId)
	{
		ULS.SendTraceTag(2119709u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - AfterReceiveResponse - Enter. SPO CorrelationId - {0}.", correlationId.ToString());
		try
		{
			ODataConnectionHelper.AfterReceiveResponse(provider, webResponse);
		}
		catch (CannotConnectException ex)
		{
			ULS.SendTraceTag(2119710u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception in invoking the ODataExtensionHandler-AfterReceiveResponse from On-Premise. SPO CorrelationId - {0}", correlationId);
			ULS.SendTraceTag(1942608u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception Details : {0}", ex);
			throw new ODataHybridException(ex);
		}
		ULS.SendTraceTag(2119711u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - AfterReceiveResponse - Exit. SPO CorrelationId - {0}.", correlationId.ToString());
	}

	private static ODataExtensionProvider GetODataExtensionProvider()
	{
		ULS.SendTraceTag(2119712u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - GetODataExtensionProvider - Enter.");
		ODataExtensionProvider oDataExtensionProvider = null;
		HttpRequest request = HttpContext.Current.Request;
		NameValueCollection headers = request.Headers;
		IDictionary<string, string> oDataExtensionProperties = ODataHybridHeaderProcessor.GetODataExtensionProperties(headers, "BCSExtensionLob-");
		if (oDataExtensionProperties != null && oDataExtensionProperties.Count > 0 && oDataExtensionProperties.ContainsKey("ODataExtensionProvider"))
		{
			string providerName = oDataExtensionProperties["ODataExtensionProvider"];
			oDataExtensionProvider = ODataSystemPropertyParser.GetODataExtensionProvider(providerName);
			if (oDataExtensionProvider != null)
			{
				IDictionary<string, string> oDataExtensionProperties2 = ODataHybridHeaderProcessor.GetODataExtensionProperties(headers, "BCSExtensionLsi-");
				oDataExtensionProvider.Initialize(GetProperties(oDataExtensionProperties), GetProperties(oDataExtensionProperties2));
			}
		}
		ULS.SendTraceTag(2119713u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - GetODataExtensionProvider - Exit.");
		return oDataExtensionProvider;
	}

	internal static INamedPropertyDictionary GetProperties(IDictionary<string, string> inputProps)
	{
		NamedPropertyDictionary namedPropertyDictionary = new NamedPropertyDictionary();
		foreach (string key in inputProps.Keys)
		{
			namedPropertyDictionary.Set(key, inputProps[key]);
		}
		return namedPropertyDictionary;
	}

	private static void SetRequestAuthentication(HttpWebRequest webRequest, ODataAuthenticationMode authenticationMode, string ssoApplicationId, string ssoProviderImplId, Guid correlationId)
	{
		ULS.SendTraceTag(2119714u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - SetRequestAuthentication - Enter. SPO CorrelationId - {0}.", correlationId.ToString());
		switch (authenticationMode)
		{
		case ODataAuthenticationMode.Anonymous:
			webRequest.Credentials = null;
			break;
		case ODataAuthenticationMode.Credentials:
		case ODataAuthenticationMode.WindowsCredentials:
		case ODataAuthenticationMode.DigestCredentials:
		case ODataAuthenticationMode.ClientCertificate:
			ULS.SendTraceTag(1376928u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "ODataHybridHelper::SetRequestAuthentication - Sso Provider Implementation Id is : {0}", ssoProviderImplId);
			ULS.SendTraceTag(1376929u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "ODataHybridHelper::SetRequestAuthentication - Sso Application Id is : {0}", ssoApplicationId);
			if (string.IsNullOrEmpty(ssoApplicationId) || string.IsNullOrEmpty(ssoProviderImplId))
			{
				string text = Resources.ResourceManager.GetString("ApplicationRegistry_ODataHybridService_IncorrectSsoDetails");
				string output = string.Format(CultureInfo.CurrentCulture, "{0}. SPO CorrelationId - {1}", new object[2] { text, correlationId });
				ULS.SendTraceTag(2119715u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, output);
				throw new ODataHybridException(text);
			}
			using (new SPMonitoredScope(true, "ODataHybridHelper.SetRequestAuthentication - Getting the Authentication Credentials from On-Premise Secure Store with SecureStoreID = " + ssoApplicationId, TraceSeverity.Verbose, new SPExecutionTimeCounter(1000u)))
			{
				ULS.SendTraceTag(1442369u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, ", Getting the Authentication Credentials from On-Premise Secure Store with SecureStoreID : {0} and Secure Store Implementation Id : {1}", ssoApplicationId, ssoProviderImplId);
				ISecureStoreProvider ssoProvider = ODataSsoHelper.GetSsoProvider(ssoProviderImplId);
				SecureStoreCredentialCollection secureStoreCredentialCollection = null;
				try
				{
					secureStoreCredentialCollection = ODataSsoHelper.GetSecureStoreCredentials(ssoProvider, ssoApplicationId);
					string username = null;
					string password = null;
					ODataSsoHelper.GetCredentialDetails(secureStoreCredentialCollection, out username, out password);
					if (!string.IsNullOrWhiteSpace(username) && !string.IsNullOrWhiteSpace(password))
					{
						webRequest.Credentials = ODataSsoHelper.GetCredentials(authenticationMode, username, password);
					}
					X509Certificate2 certificate = null;
					ODataSsoHelper.GetCertificateCredentialDetails(secureStoreCredentialCollection, out certificate);
					if (certificate != null)
					{
						webRequest.ClientCertificates.Add(certificate);
					}
				}
				catch (SecureStoreCredentialsNotFoundException ex)
				{
					string format = Resources.ResourceManager.GetString("ApplicationRegistry_ODataHybridService_AuthenticationError");
					string message = string.Format(CultureInfo.CurrentCulture, format, new object[1] { ssoApplicationId });
					ULS.SendTraceTag(2119744u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception getting the Credentials for the user in On-Premise : {0}. SPO CorrelationId - {1}", ex.ToString(), correlationId);
					throw new ODataHybridException(message, HttpStatusCode.Unauthorized);
				}
				catch (SecureStoreTargetApplicationNotFoundException ex2)
				{
					ULS.SendTraceTag(2101507u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Missing Secure Store Credentials : {0}", ex2.ToString());
					throw new ODataHybridException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Missing_SecureStoreTargetApplication"), new object[1] { ex2.TargetApplicationId }), ex2);
				}
				finally
				{
					secureStoreCredentialCollection?.Dispose();
				}
			}
			break;
		}
		ULS.SendTraceTag(2119745u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - SetRequestAuthentication - Exit. SPO CorrelationId - {0}.", correlationId.ToString());
	}

	private static void SetRequestHeaders(HttpWebRequest webRequest, IDictionary<string, string> headers)
	{
		ULS.SendTraceTag(2119746u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - SetRequestHeaders - Enter.");
		if (headers != null && headers.Count > 0)
		{
			foreach (string key in headers.Keys)
			{
				switch (key)
				{
				case "Accept":
					webRequest.Accept = headers[key];
					break;
				case "Content-Type":
					webRequest.ContentType = headers[key];
					break;
				default:
					webRequest.Headers[key] = headers[key];
					break;
				}
			}
		}
		ULS.SendTraceTag(2119747u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - SetRequestHeaders - Exit.");
	}

	private static void SetCredentialsUriHeader(string ssoApplicationId, string ssoProviderImplId, Guid correlationId)
	{
		ULS.SendTraceTag(2119748u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - SetCredentialsUriHeader - Enter. SPO CorrelationId - {0}.", correlationId.ToString());
		ISecureStoreProvider ssoProvider = ODataSsoHelper.GetSsoProvider(ssoProviderImplId);
		ISecureStoreProviderExtended secureStoreProviderExtended = ssoProvider as ISecureStoreProviderExtended;
		bool flag = true;
		if (secureStoreProviderExtended != null)
		{
			ITargetApplicationDefinition targetApplication = secureStoreProviderExtended.GetTargetApplication(ssoApplicationId);
			if (targetApplication == null || (targetApplication.Type & TargetApplicationType.Group) != TargetApplicationType.Individual)
			{
				flag = false;
			}
		}
		ICredentialEntry credentialEntry = ssoProvider as ICredentialEntry;
		if (flag && credentialEntry != null)
		{
			Uri uri = null;
			try
			{
				using (new SPMonitoredScope(true, "ODataHybridHelper.SetCredentialsUriHeader: ssoProviderType.GetCredentialManagementUrl: ssoProviderType : " + ssoProvider.GetType(), TraceSeverity.Verbose, new SPExecutionTimeCounter(1000u)))
				{
					uri = credentialEntry.GetCredentialManagementUrl(ssoApplicationId);
				}
			}
			catch (SecureStoreException)
			{
			}
			if (uri != null)
			{
				AuthenticationException bdcAuthenticationException = new AuthenticationException(string.Empty, null, uri);
				string fullCredentialsUrl = BdcClientUtil.GetFullCredentialsUrl(bdcAuthenticationException);
				if (!string.IsNullOrEmpty(fullCredentialsUrl))
				{
					ULS.SendTraceTag(2119749u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "ODataHybridHelper - SetCredentialsUriHeader - Credential Management Uri : {0}. SPO CorrelationId - {1}", fullCredentialsUrl, correlationId.ToString());
					HttpResponse response = HttpContext.Current.Response;
					ODataHybridHeaderProcessor.SetCredentialsManagementUri(response.Headers, fullCredentialsUrl);
				}
			}
		}
		ULS.SendTraceTag(2119750u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - SetCredentialsUriHeader - Exit. SPO CorrelationId - {0}.", correlationId.ToString());
	}

	private static CultureInfo SwitchCulture(NameValueCollection headers)
	{
		ULS.SendTraceTag(2119751u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - SwitchCulture - Enter.");
		CultureInfo result = null;
		try
		{
			string cultureName = GetCultureName(headers);
			if (!string.IsNullOrEmpty(cultureName))
			{
				CultureInfo cultureInfo = CultureInfo.GetCultureInfo(cultureName);
				result = CultureInfo.CurrentCulture;
				Thread.CurrentThread.CurrentCulture = cultureInfo;
			}
		}
		catch (CultureNotFoundException ex)
		{
			ULS.SendTraceTag(1974627u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "ODataHybridHelper::InvokeODataService - GetCultureInfo for culture : {0} threw exception.");
			ULS.SendTraceTag(1974656u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "ODataHybridHelper::InvokeODataService - Exception Details : {0}.", ex.ToString());
		}
		ULS.SendTraceTag(2119752u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - SwitchCulture - Exit.");
		return result;
	}

	private static void RestoreCulture(CultureInfo oldCulture)
	{
		ULS.SendTraceTag(2119753u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - RestoreCulture - Enter.");
		if (oldCulture != null)
		{
			Thread.CurrentThread.CurrentCulture = oldCulture;
		}
		ULS.SendTraceTag(2119754u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - RestoreCulture - Exit.");
	}

	private static string GetCultureName(NameValueCollection headers)
	{
		ULS.SendTraceTag(2119755u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - GetCultureName - Enter.");
		string result = string.Empty;
		List<string> source = new List<string>(headers.AllKeys);
		if (source.Contains("BCSOData-CultureInfo", StringComparer.OrdinalIgnoreCase))
		{
			result = headers["BCSOData-CultureInfo"];
		}
		ULS.SendTraceTag(2119756u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataHybridHelper - GetCultureName - Exit.");
		return result;
	}

	private static Guid GetSpoCorrelationId()
	{
		HttpRequest request = HttpContext.Current.Request;
		NameValueCollection headers = request.Headers;
		string oDataHeaderValue = ODataHybridHeaderProcessor.GetODataHeaderValue(headers, "SPActivityId");
		Guid result = Guid.Empty;
		Guid.TryParse(oDataHeaderValue, out result);
		return result;
	}

	private static string GetSpoLobId()
	{
		HttpRequest request = HttpContext.Current.Request;
		NameValueCollection headers = request.Headers;
		return ODataHybridHeaderProcessor.GetODataHeaderValue(headers, "SPLobId");
	}
}
