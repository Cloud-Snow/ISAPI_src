using System;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Cache;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Threading;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal class SPWnsAuthorizationTokenProvider : ISPWnsAuthTokenProvider
{
	[DataContract]
	private class OAuthToken
	{
		[DataMember(Name = "access_token")]
		public string AccessToken { get; set; }

		[DataMember(Name = "token_type")]
		public string TokenType { get; set; }
	}

	private const int c_AuthTimeout = 10000;

	private static string s_strToken;

	private static ISPReaderWriterLock s_tokenLock = SPReaderWriterLock.Create("Wns AuthToken Lock", ULSCat.msoulscat_WSS_Alerts, 10000, LockRecursionPolicy.NoRecursion, 5000);

	private ISPWnsConfigurationSettings m_settings;

	internal SPWnsAuthorizationTokenProvider(ISPWnsConfigurationSettings settings)
	{
		if (settings == null)
		{
			throw new ArgumentNullException("settings");
		}
		m_settings = settings;
	}

	private OAuthToken GetOAuthTokenFromJson(string jsonString)
	{
		using MemoryStream stream = new MemoryStream(Encoding.Unicode.GetBytes(jsonString));
		DataContractJsonSerializer dataContractJsonSerializer = new DataContractJsonSerializer(typeof(OAuthToken));
		return (OAuthToken)dataContractJsonSerializer.ReadObject(stream);
	}

	private string CreateAuthorizationToken()
	{
		string result = null;
		using (new SPMonitoredScope("Create Wns AuthToken", 10000u))
		{
			try
			{
				string data = string.Format(CultureInfo.InvariantCulture, "grant_type=client_credentials&client_id={0}&client_secret={1}&scope={2}", new object[3]
				{
					SPEncode.UrlEncode(m_settings.ClientId),
					SPEncode.UrlEncode(m_settings.ClientSecretInternal),
					SPEncode.UrlEncode(m_settings.ChannelScope)
				});
				string text = null;
				using (SPWebClient sPWebClient = new SPWebClient())
				{
					sPWebClient.Timeout = 10000;
					sPWebClient.CachePolicy = new RequestCachePolicy(RequestCacheLevel.NoCacheNoStore);
					sPWebClient.Headers.Add(HttpRequestHeader.ContentType, "application/x-www-form-urlencoded");
					text = sPWebClient.UploadString(m_settings.AuthTokenUrl, data);
				}
				if (string.IsNullOrWhiteSpace(text))
				{
					throw new InvalidOperationException("Missing or incorrect token response");
				}
				OAuthToken oAuthTokenFromJson = GetOAuthTokenFromJson(text);
				if (oAuthTokenFromJson == null || string.IsNullOrWhiteSpace(oAuthTokenFromJson.AccessToken) || string.IsNullOrWhiteSpace(oAuthTokenFromJson.TokenType) || !StringComparer.OrdinalIgnoreCase.Equals("Bearer", oAuthTokenFromJson.TokenType))
				{
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Missing or incorrect token type {0}", new object[1] { (oAuthTokenFromJson != null && oAuthTokenFromJson.TokenType != null) ? oAuthTokenFromJson.TokenType : "NULL" }));
				}
				result = oAuthTokenFromJson.AccessToken;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(4478726u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.High, "Error fetching Wns authorization token. {0}", ex);
			}
		}
		return result;
	}

	public string GetAuthorizationToken()
	{
		string text = null;
		using (s_tokenLock.AcquireReaderLock())
		{
			text = s_strToken;
		}
		if (text == null)
		{
			using (s_tokenLock.AcquireWriterLock())
			{
				if (s_strToken == null)
				{
					s_strToken = CreateAuthorizationToken();
				}
				text = s_strToken;
			}
		}
		return text;
	}

	public void ClearAuthorizationToken(string strTokenToClear)
	{
		bool flag = false;
		ULS.SendTraceTag(4478727u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Medium, "Clearing Wns auth token.");
		using (s_tokenLock.AcquireReaderLock())
		{
			if (s_strToken != null && StringComparer.OrdinalIgnoreCase.Equals(s_strToken, strTokenToClear))
			{
				flag = true;
			}
		}
		if (flag)
		{
			using (s_tokenLock.AcquireWriterLock())
			{
				s_strToken = null;
			}
		}
	}
}
