using System;
using System.Collections.Generic;
using System.IdentityModel.Tokens;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Security.Claims;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using Microsoft.IdentityModel.Clients.ActiveDirectory;

namespace Microsoft.Office.Server.Search.Analytics.SpoToOlsUtils;

internal static class SpoToOlsAuthentication
{
	internal const string CertThumbprint = "2A36772D5C0456716B4A0D1997EF90316CBA2A1A";

	internal const string AadInstance = "https://login.windows-ppe.net/";

	internal const string ClientId = "b4114287-89e4-4209-bd99-b7d4919bcf64";

	internal const string ExoScopes = "RoamingSettings.ReadWrite Mail.Read";

	internal const string OlsEndPoint = "https://sdfpilot.outlook.com/api/beta/me/";

	internal static X509Certificate2 GetCertificate()
	{
		X509Store x509Store = new X509Store(StoreName.My, StoreLocation.LocalMachine);
		try
		{
			x509Store.Open(OpenFlags.ReadOnly);
			X509Certificate2Collection x509Certificate2Collection = x509Store.Certificates.Find(X509FindType.FindByThumbprint, "2A36772D5C0456716B4A0D1997EF90316CBA2A1A", validOnly: false);
			return (x509Certificate2Collection.Count == 0) ? null : x509Certificate2Collection[0];
		}
		finally
		{
			x509Store.Close();
		}
	}

	internal static string GetAppToken(Guid tenantId)
	{
		//IL_0027: Unknown result type (might be due to invalid IL or missing references)
		//IL_002d: Expected O, but got Unknown
		//IL_0047: Unknown result type (might be due to invalid IL or missing references)
		//IL_004d: Expected O, but got Unknown
		string text = ((tenantId == Guid.Empty) ? "https://login.windows-ppe.net/common" : ("https://login.windows-ppe.net/" + tenantId));
		AuthenticationContext val = new AuthenticationContext(text, false);
		X509Certificate2 certificate = GetCertificate();
		if (certificate == null)
		{
			throw new ArgumentException("No OfficeGraph certificate found");
		}
		ClientAssertionCertificate val2 = new ClientAssertionCertificate("b4114287-89e4-4209-bd99-b7d4919bcf64", certificate);
		AuthenticationResult val3 = val.AcquireToken("https://sdfpilot.outlook.com/", val2);
		return val3.AccessToken;
	}

	internal static string MintOuterToken(string smtpAddress, string objectIdentifier, string scopes, string actorToken)
	{
		//IL_0001: Unknown result type (might be due to invalid IL or missing references)
		//IL_0007: Expected O, but got Unknown
		//IL_0172: Unknown result type (might be due to invalid IL or missing references)
		//IL_0179: Expected O, but got Unknown
		//IL_0179: Unknown result type (might be due to invalid IL or missing references)
		//IL_0185: Expected O, but got Unknown
		JwtSecurityToken val = new JwtSecurityToken(actorToken);
		string text = val.Audiences.FirstOrDefault();
		string value = val.Claims.Single((Claim a) => a.Type == "appid").Value;
		string value2 = val.Claims.Single((Claim a) => a.Type == "tid").Value;
		string text2 = value + "@" + value2;
		List<Claim> list = new List<Claim>();
		list.Add(new Claim("ver", "app_asserted_user_v1"));
		list.Add(new Claim("appid", value));
		list.Add(new Claim("tid", value2));
		list.Add(new Claim("appidacr", "2"));
		list.Add(new Claim("acr", "1"));
		list.Add(new Claim("smtp", smtpAddress));
		list.Add(new Claim("actortoken", actorToken));
		List<Claim> list2 = list;
		if (!string.IsNullOrEmpty(objectIdentifier))
		{
			list2.Add(new Claim("oid", objectIdentifier));
		}
		if (!string.IsNullOrEmpty(scopes))
		{
			list2.Add(new Claim("scp", scopes));
		}
		JwtSecurityToken token = new JwtSecurityToken(text2, text, (IEnumerable<Claim>)list2, (DateTime?)DateTime.UtcNow, (DateTime?)DateTime.UtcNow.AddHours(1.0), (SigningCredentials)null);
		return ((SecurityTokenHandler)new JwtSecurityTokenHandler()).WriteToken((SecurityToken)(object)token);
	}

	internal static HttpStatusCode MakeHttpPostRequest(string token, string address, string data)
	{
		HttpClient httpClient = new HttpClient();
		httpClient.BaseAddress = new Uri(address);
		HttpClient httpClient2 = httpClient;
		httpClient2.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);
		httpClient2.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
		HttpRequestMessage httpRequestMessage = new HttpRequestMessage(HttpMethod.Post, "relativeAddress");
		httpRequestMessage.Content = new StringContent(data, Encoding.UTF8, "application/json");
		HttpRequestMessage httpRequestMessage2 = httpRequestMessage;
		HttpResponseMessage result = httpClient2.PostAsync(new Uri(address), httpRequestMessage2.Content).Result;
		return result.StatusCode;
	}
}
