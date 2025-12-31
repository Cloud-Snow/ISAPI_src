using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Net;
using System.Reflection;
using System.Security.Authentication;
using System.Security.Permissions;
using Microsoft.Exchange.WebServices.Autodiscover;
using Microsoft.Exchange.WebServices.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.IdentityModel;
using Microsoft.SharePoint.IdentityModel.OAuth2;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Discovery.Internal;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class AutodiscoverHelper
{
	internal sealed class AutodiscoverClient
	{
		private class AutodiscoverTraceListener : ITraceListener
		{
			public void Trace(string traceType, string traceMessage)
			{
				ULS.SendTraceTag(1978528u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.VerboseEx, "{0}: {1}", traceType, traceMessage);
			}
		}

		private AutodiscoverService service;

		private WebHeaderCollection responseHeaders;

		internal AutodiscoverClient()
		{
			//IL_0008: Unknown result type (might be due to invalid IL or missing references)
			//IL_0012: Expected O, but got Unknown
			//IL_002b: Unknown result type (might be due to invalid IL or missing references)
			//IL_0035: Expected O, but got Unknown
			service = new AutodiscoverService((ExchangeVersion)4);
			((ExchangeServiceBase)service).UseDefaultCredentials = false;
			((ExchangeServiceBase)service).OnResponseHeadersCaptured += new ResponseHeadersCapturedHandler(OnResponseHeadersCaptured);
			((ExchangeServiceBase)service).ClientRequestId = ULS.CorrelationGet().ToString();
			((ExchangeServiceBase)service).ReturnClientRequestId = true;
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.VerboseEx))
			{
				((ExchangeServiceBase)service).TraceEnabled = true;
				((ExchangeServiceBase)service).TraceFlags = (TraceFlags)long.MaxValue;
				((ExchangeServiceBase)service).TraceListener = (ITraceListener)(object)new AutodiscoverTraceListener();
			}
		}

		private void OnResponseHeadersCaptured(WebHeaderCollection responseHeaders)
		{
			this.responseHeaders = responseHeaders;
		}

		internal void Autodiscover(IEnumerable<AutodiscoverSetting> request, string emailAddress, AutodiscoverResponse response, ExchangeSettings exchangeSettings)
		{
			//IL_0202: Expected O, but got Unknown
			//IL_026b: Expected O, but got Unknown
			//IL_0327: Expected O, but got Unknown
			//IL_0358: Expected O, but got Unknown
			//IL_0386: Expected O, but got Unknown
			//IL_03b4: Expected O, but got Unknown
			//IL_01a6: Unknown result type (might be due to invalid IL or missing references)
			//IL_01bb: Unknown result type (might be due to invalid IL or missing references)
			List<UserSettingName> list = new List<UserSettingName>();
			list.Add((UserSettingName)80);
			list.AddRange(request.Select((AutodiscoverSetting url) => UserSettingFromAutodiscoverUrl(url)));
			list.AddRange(request.Select((AutodiscoverSetting url) => AlternateUserSettingFromAutodiscoverUrl(url)));
			HashSet<UserSettingName> collection = new HashSet<UserSettingName>(list);
			list.Clear();
			list.AddRange(collection);
			try
			{
				string autodiscoverDomain = exchangeSettings.AutodiscoverDomain;
				if (!string.IsNullOrEmpty(autodiscoverDomain))
				{
					service.Domain = autodiscoverDomain;
				}
			}
			catch (ArgumentException ex)
			{
				ULS.SendTraceTag(2123680u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "Autodiscover Failed Due to Invalid Autodiscover Domain: " + ex.Message);
				response.Error = AutodiscoverError.InvalidAutodiscoverDomain;
			}
			try
			{
				ConfigureOAuthAppCredentials(service, exchangeSettings);
			}
			catch (FormatException ex2)
			{
				ULS.SendTraceTag(1978517u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "Autodiscover Failed due to Invalid Email Address: " + ex2.Message);
				response.Error = AutodiscoverError.InvalidUser;
			}
			catch (ArgumentOutOfRangeException ex3)
			{
				ULS.SendTraceTag(1978518u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "Autodiscover Failed To Create OAuth Credentials: {0}" + ex3.Message);
				response.Error = AutodiscoverError.OAuthNotSupported;
				return;
			}
			catch (InvalidOperationException ex4)
			{
				ULS.SendTraceTag(2123681u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "Autodiscover Failed To Create OAuth Credentials: {0}" + ex4.Message);
				response.Error = AutodiscoverError.OAuthNotSupported;
				return;
			}
			catch (NotSupportedException ex5)
			{
				ULS.SendTraceTag(2123682u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "Autodiscover Failed To Create OAuth Credentials: {0}" + ex5.Message);
				response.Error = AutodiscoverError.OAuthNotSupported;
				return;
			}
			try
			{
				GetUserSettingsResponse userSettings = service.GetUserSettings(emailAddress, list.ToArray());
				if ((int)((AutodiscoverResponse)userSettings).ErrorCode == 0)
				{
					ProcessAutodiscoverResponse(request, response, userSettings);
				}
				else
				{
					response.Error = GetErrorFor(((AutodiscoverResponse)userSettings).ErrorCode);
				}
			}
			catch (AuthenticationException ex6)
			{
				ULS.SendTraceTag(1978519u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "Autodiscover Failed due to Authentication Exception: " + ex6.Message);
				response.Error = AutodiscoverError.UnknownError;
			}
			catch (ServiceValidationException ex7)
			{
				ServiceValidationException ex8 = ex7;
				ULS.SendTraceTag(1978520u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "Autodiscover Failed due to Invalid Request: " + ((Exception)(object)ex8).Message);
				response.Error = AutodiscoverError.InvalidUser;
			}
			catch (UriFormatException ex9)
			{
				ULS.SendTraceTag(1978521u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Unexpected, "Autodiscover returned invalid url: {0}", ex9.Message);
				response.Error = AutodiscoverError.UrlNotAvailable;
			}
			catch (ServiceRequestException ex10)
			{
				ServiceRequestException ex11 = ex10;
				response.Error = AutodiscoverError.UnknownError;
				WebException ex12 = ((Exception)(object)ex11).InnerException as WebException;
				if (((Exception)(object)ex11).InnerException != null && ((Exception)(object)ex11).InnerException.InnerException != null)
				{
					ULS.SendTraceTag(1978522u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "OAuth Exception: " + ((Exception)(object)ex11).InnerException.InnerException.Message);
					response.Error = AutodiscoverError.OAuthException;
				}
				else if (ex12 != null && ex12.Response is HttpWebResponse && ((HttpWebResponse)ex12.Response).StatusCode == HttpStatusCode.Unauthorized)
				{
					response.Error = AutodiscoverError.UnauthorizedUser;
				}
				ULS.SendTraceTag(1978523u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "ServiceRequestException: " + ((Exception)(object)ex11).Message);
			}
			catch (ServiceResponseException ex13)
			{
				ServiceResponseException ex14 = ex13;
				ULS.SendTraceTag(2123683u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "ServiceResponseException: " + ((Exception)(object)ex14).Message);
				response.Error = AutodiscoverError.UnknownError;
			}
			catch (AutodiscoverLocalException ex15)
			{
				AutodiscoverLocalException ex16 = ex15;
				ULS.SendTraceTag(1978524u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "AutodiscoverLocalException: " + ((Exception)(object)ex16).Message);
				response.Error = AutodiscoverError.UnknownError;
			}
			catch (AutodiscoverRemoteException ex17)
			{
				AutodiscoverRemoteException ex18 = ex17;
				ULS.SendTraceTag(1978525u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "AutodiscoverRemoteException: " + ((Exception)(object)ex18).Message);
				response.Error = AutodiscoverError.UnknownError;
			}
			catch (AutodiscoverResponseException ex19)
			{
				AutodiscoverResponseException ex20 = ex19;
				ULS.SendTraceTag(1978526u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "AutodiscoverResponseException: " + ((Exception)(object)ex20).Message);
				response.Error = AutodiscoverError.UnknownError;
			}
			catch (Exception ex21)
			{
				ULS.SendExceptionTag(1978527u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ex21);
				throw;
			}
			finally
			{
				ExchangeAdapter.LogCorrelationInfo((ExchangeServiceBase)(object)service);
				if (response.Error != AutodiscoverError.NoError)
				{
					ULS.SendTraceTag(2208712u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "Autodiscover Diagnostics EWS Client Version: {0}. Error code: {1}", FileVersionInfo.GetVersionInfo(Assembly.GetAssembly(((object)service).GetType()).Location).FileVersion, response.Error);
					if (responseHeaders != null)
					{
						ULS.SendTraceTag(2208713u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "Autodiscover Diagnostics Response Headers: {0}", responseHeaders);
						responseHeaders = null;
					}
				}
			}
		}

		private static void ConfigureOAuthAppCredentials(AutodiscoverService service, ExchangeSettings exchangeSettings)
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				//IL_001e: Unknown result type (might be due to invalid IL or missing references)
				//IL_0028: Expected O, but got Unknown
				SPOAuth2BearerCredentials sPOAuth2BearerCredentials = SPOAuth2BearerCredentials.Create(SPIdentityContext.Current, null, exchangeSettings.Realm);
				((ExchangeServiceBase)service).Credentials = (ExchangeCredentials)new OAuthCredentials((ICredentials)sPOAuth2BearerCredentials);
			});
			((ExchangeServiceBase)service).HttpHeaders.Add(HttpRequestHeader.Authorization.ToString(), "Bearer");
			((ExchangeServiceBase)service).UserAgent = ExchangeAdapter.GetUserAgentString(exchangeSettings);
		}

		private static void ProcessAutodiscoverResponse(IEnumerable<AutodiscoverSetting> request, AutodiscoverResponse response, GetUserSettingsResponse getSettingsResponse)
		{
			string input = null;
			if (!getSettingsResponse.TryGetSettingValue<string>((UserSettingName)80, ref input))
			{
				response.Error = AutodiscoverError.UnsupportedVersion;
				return;
			}
			if (!Version.TryParse(input, out var result) || result.Major < 15)
			{
				response.Error = AutodiscoverError.UnsupportedVersion;
				return;
			}
			Dictionary<AutodiscoverSetting, Uri> dictionary = new Dictionary<AutodiscoverSetting, Uri>();
			foreach (AutodiscoverSetting item in request)
			{
				object responseUrl = GetResponseUrl(getSettingsResponse, item);
				if (responseUrl == null)
				{
					response.Error = AutodiscoverError.UrlNotAvailable;
					return;
				}
				Uri urlFromResponseData = GetUrlFromResponseData(responseUrl);
				if (urlFromResponseData == null)
				{
					response.Error = AutodiscoverError.UrlNotAvailable;
					return;
				}
				dictionary[item] = urlFromResponseData;
			}
			response.Urls = dictionary;
		}

		private static Uri GetUrlFromResponseData(object responseData)
		{
			WebClientUrlCollection val = (WebClientUrlCollection)((responseData is WebClientUrlCollection) ? responseData : null);
			string text = responseData as string;
			if (val != null && val.Urls.Any())
			{
				return new Uri(val.Urls.First().Url);
			}
			if (text != null)
			{
				return new Uri(text, UriKind.RelativeOrAbsolute);
			}
			return null;
		}

		private static object GetResponseUrl(GetUserSettingsResponse getSettingsResponse, AutodiscoverSetting adurl)
		{
			//IL_0004: Unknown result type (might be due to invalid IL or missing references)
			//IL_0014: Unknown result type (might be due to invalid IL or missing references)
			object result = null;
			if (!getSettingsResponse.TryGetSettingValue<object>(UserSettingFromAutodiscoverUrl(adurl), ref result) && !getSettingsResponse.TryGetSettingValue<object>(AlternateUserSettingFromAutodiscoverUrl(adurl), ref result))
			{
				return null;
			}
			return result;
		}

		private static AutodiscoverError GetErrorFor(AutodiscoverErrorCode autodiscoverErrorCode)
		{
			//IL_0000: Unknown result type (might be due to invalid IL or missing references)
			//IL_0001: Unknown result type (might be due to invalid IL or missing references)
			//IL_0002: Unknown result type (might be due to invalid IL or missing references)
			//IL_0004: Unknown result type (might be due to invalid IL or missing references)
			//IL_001e: Expected I4, but got Unknown
			return (autodiscoverErrorCode - 3) switch
			{
				3 => AutodiscoverError.UrlNotAvailable, 
				0 => AutodiscoverError.InvalidUser, 
				4 => AutodiscoverError.ServerBusy, 
				_ => AutodiscoverError.UnknownError, 
			};
		}

		private static UserSettingName UserSettingFromAutodiscoverUrl(AutodiscoverSetting setting)
		{
			return (UserSettingName)(setting switch
			{
				AutodiscoverSetting.UserMSOnline => 78, 
				AutodiscoverSetting.PhotosUrl => 61, 
				AutodiscoverSetting.EcpPhotoUrl => 51, 
				AutodiscoverSetting.ExchangeControlPanelUrl => 44, 
				AutodiscoverSetting.CreateCollaborationMailboxUrl => 41, 
				AutodiscoverSetting.LinkCollaborationMailboxUrl => 40, 
				AutodiscoverSetting.ManageCollaborationMailboxUrl => 42, 
				AutodiscoverSetting.ExchangeWebServicesUrl => 58, 
				_ => 63, 
			});
		}

		private static UserSettingName AlternateUserSettingFromAutodiscoverUrl(AutodiscoverSetting setting)
		{
			return (UserSettingName)(setting switch
			{
				AutodiscoverSetting.UserMSOnline => 78, 
				AutodiscoverSetting.PhotosUrl => 61, 
				AutodiscoverSetting.EcpPhotoUrl => 51, 
				AutodiscoverSetting.ExchangeControlPanelUrl => 6, 
				AutodiscoverSetting.CreateCollaborationMailboxUrl => 41, 
				AutodiscoverSetting.LinkCollaborationMailboxUrl => 40, 
				AutodiscoverSetting.ManageCollaborationMailboxUrl => 42, 
				AutodiscoverSetting.ExchangeWebServicesUrl => 20, 
				_ => 25, 
			});
		}
	}

	private const int RequiredExchangeVersion = 15;

	private const string EwsAssemblyName = "Microsoft.Exchange.WebServices";

	private AutodiscoverClient client;

	public AutodiscoverHelper()
	{
		try
		{
			client = new AutodiscoverClient();
		}
		catch (FileLoadException ex)
		{
			if (ex.FileName.StartsWith("Microsoft.Exchange.WebServices", StringComparison.Ordinal))
			{
				client = null;
				return;
			}
			throw;
		}
		catch (FileNotFoundException ex2)
		{
			if (ex2.FileName.StartsWith("Microsoft.Exchange.WebServices", StringComparison.Ordinal))
			{
				client = null;
				return;
			}
			throw;
		}
	}

	public AutodiscoverResponse Autodiscover(IEnumerable<AutodiscoverSetting> request, string emailAddress, ExchangeSettings exchangeSettings)
	{
		AutodiscoverResponse autodiscoverResponse = new AutodiscoverResponse();
		if (client == null)
		{
			autodiscoverResponse.Error = AutodiscoverError.ExchangeClientNotAvailable;
		}
		else
		{
			client.Autodiscover(request, emailAddress, autodiscoverResponse, exchangeSettings);
		}
		return autodiscoverResponse;
	}
}
