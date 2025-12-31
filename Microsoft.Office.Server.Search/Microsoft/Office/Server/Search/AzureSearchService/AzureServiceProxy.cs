using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Runtime.InteropServices;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using Microsoft.Ceres.ContentEngine.ContentPush.Encryption;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration.ContentPush;
using Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers;
using Microsoft.Office.Server.Search.SpAclParser;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Search.ContentPush;
using Microsoft.SharePoint.IdentityModel;
using Microsoft.SharePoint.IdentityModel.OAuth2;

namespace Microsoft.Office.Server.Search.AzureSearchService;

[ClassInterface(ClassInterfaceType.None)]
[ComVisible(true)]
[Guid("0FF1CE16-0042-0000-0000-000000000000")]
[ProgId("OSearch16.AzureServiceProxy")]
internal class AzureServiceProxy : MarshalByRefObject, IAzureServiceProxy
{
	private const int m_maxErrorMessageLength = 200;

	private const string m_apiVersion = "v1.0";

	private static string m_testId;

	private static IEnumerable<X509Certificate2> m_EncryptionCerts = null;

	private static object m_EncryptionCertsLock = new object();

	private static string m_AzureServiceLocation = null;

	private static object m_AzureServiceLocationLock = new object();

	private static object m_ContentFarmIdLock = new object();

	private static string m_ContentFarmId = string.Empty;

	public ulong SubmitDocuments(string azureServiceLocation, string authRealm, string SPOServiceTenantID, string SearchContentService_ContentFarmId, string portalURL, string testId, string farmLabel, string encryptionCert, bool allowUnencryptedSubmit, sSubmitDocument[] documents, out sDocumentResult[] results, out sAzureRequestInfo RequestInfo)
	{
		RequestInfo = default(sAzureRequestInfo);
		results = new sDocumentResult[documents.Length];
		m_testId = testId;
		try
		{
			object obj = default(object);
			if (m_EncryptionCerts == null)
			{
				if (!string.IsNullOrEmpty(encryptionCert))
				{
					bool lockTaken = false;
					try
					{
						Monitor.Enter(obj = m_EncryptionCertsLock, ref lockTaken);
						if (m_EncryptionCerts == null)
						{
							byte[] rawData = Convert.FromBase64String(encryptionCert);
							List<X509Certificate2> list = new List<X509Certificate2>(1);
							X509Certificate2 x509Certificate = new X509Certificate2();
							x509Certificate.Import(rawData);
							list.Add(x509Certificate);
							m_EncryptionCerts = list;
						}
					}
					finally
					{
						if (lockTaken)
						{
							Monitor.Exit(obj);
						}
					}
				}
				else if (!string.IsNullOrEmpty(portalURL) && !string.IsNullOrEmpty(authRealm))
				{
					bool lockTaken2 = false;
					try
					{
						Monitor.Enter(obj = m_EncryptionCertsLock, ref lockTaken2);
						if (m_EncryptionCerts == null)
						{
							m_EncryptionCerts = GetCerts(portalURL, authRealm);
						}
					}
					finally
					{
						if (lockTaken2)
						{
							Monitor.Exit(obj);
						}
					}
				}
				else if (!string.IsNullOrEmpty(farmLabel))
				{
					bool lockTaken3 = false;
					try
					{
						Monitor.Enter(obj = m_EncryptionCertsLock, ref lockTaken3);
						if (m_EncryptionCerts == null)
						{
							Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.X509KeyStoreFactory keyStoreFactory = new Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.X509KeyStoreFactory(StoreLocation.LocalMachine);
							Microsoft.Office.Server.Search.Administration.ContentPush.CertificateReader certificateReader = new Microsoft.Office.Server.Search.Administration.ContentPush.CertificateReader(keyStoreFactory);
							IList<X509Certificate2> rawCertificatesForFarm = certificateReader.GetRawCertificatesForFarm(farmLabel);
							if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.Verbose))
							{
								ULS.SendTraceTag(7419733u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.Verbose, "AzureServiceProxy::SubmitDocuments: Found {0} certificate(s) for farm {1}", rawCertificatesForFarm.Count, farmLabel);
							}
							if (rawCertificatesForFarm.Count > 0)
							{
								m_EncryptionCerts = rawCertificatesForFarm;
							}
							else
							{
								ULS.SendTraceTag(7619913u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "No encryption certificates found for farm label {0} in local cert store", farmLabel);
							}
						}
					}
					finally
					{
						if (lockTaken3)
						{
							Monitor.Exit(obj);
						}
					}
				}
				else if (!allowUnencryptedSubmit)
				{
					throw new Microsoft.Office.Server.Search.AzureSearchService.AzureException("Neither cert server nor farm label configured, unable to retrieve encryption certificates, cannot submit documents to Azure (unecrypted submit is not allowed)");
				}
			}
			if (string.IsNullOrEmpty(m_AzureServiceLocation))
			{
				if (!string.IsNullOrEmpty(azureServiceLocation))
				{
					bool lockTaken4 = false;
					try
					{
						Monitor.Enter(obj = m_AzureServiceLocationLock, ref lockTaken4);
						if (m_AzureServiceLocation == null)
						{
							if (azureServiceLocation[azureServiceLocation.Length - 1] == '/')
							{
								azureServiceLocation = azureServiceLocation.Substring(0, azureServiceLocation.Length - 1);
							}
							m_AzureServiceLocation = azureServiceLocation;
						}
					}
					finally
					{
						if (lockTaken4)
						{
							Monitor.Exit(obj);
						}
					}
				}
				else
				{
					if (string.IsNullOrEmpty(portalURL) || string.IsNullOrEmpty(authRealm))
					{
						throw new Microsoft.Office.Server.Search.AzureSearchService.AzureException("AzureServiceLocation is not set and AzurePlugin was not able to get it from configuration server");
					}
					bool lockTaken5 = false;
					try
					{
						Monitor.Enter(obj = m_AzureServiceLocationLock, ref lockTaken5);
						if (string.IsNullOrEmpty(m_AzureServiceLocation))
						{
							GetAzureTenantInfo(portalURL, authRealm, out m_AzureServiceLocation, "EndpointAddress");
						}
					}
					finally
					{
						if (lockTaken5)
						{
							Monitor.Exit(obj);
						}
					}
				}
			}
			if (string.IsNullOrEmpty(m_ContentFarmId))
			{
				if (!string.IsNullOrEmpty(SearchContentService_ContentFarmId))
				{
					bool lockTaken6 = false;
					try
					{
						Monitor.Enter(obj = m_ContentFarmIdLock, ref lockTaken6);
						if (string.IsNullOrEmpty(m_ContentFarmId))
						{
							m_ContentFarmId = SearchContentService_ContentFarmId;
						}
					}
					finally
					{
						if (lockTaken6)
						{
							Monitor.Exit(obj);
						}
					}
				}
				else if (!string.IsNullOrEmpty(portalURL) && !string.IsNullOrEmpty(authRealm))
				{
					bool lockTaken7 = false;
					try
					{
						Monitor.Enter(obj = m_ContentFarmIdLock, ref lockTaken7);
						if (string.IsNullOrEmpty(m_ContentFarmId))
						{
							GetAzureTenantInfo(portalURL, authRealm, out m_ContentFarmId, "ServiceProperties");
						}
					}
					finally
					{
						if (lockTaken7)
						{
							Monitor.Exit(obj);
						}
					}
				}
			}
			Uri uri = new Uri(m_AzureServiceLocation);
			string host = uri.Host;
			MultipartContent multipartContent = new MultipartContent("mixed");
			bool flag = false;
			MultipartContent multipartContent2 = new MultipartContent("mixed");
			int num = 0;
			for (num = 0; num < documents.Length; num++)
			{
				string text = documents[num].TenantID;
				if (text[0] == '{' && text[text.Length - 1] == '}')
				{
					text = text.Substring(1, text.Length - 2);
				}
				string text2;
				using (SHA256CryptoServiceProvider sHA256CryptoServiceProvider = new SHA256CryptoServiceProvider())
				{
					byte[] array = sHA256CryptoServiceProvider.ComputeHash(Encoding.UTF8.GetBytes(documents[num].DocIDString));
					text2 = BitConverter.ToString(array).Replace("-", "").ToLower();
				}
				string sPOIndexTypeName = documents[num].SPOIndexTypeName;
				string correlationID = documents[num].CorrelationID;
				string text3 = string.Format(CultureInfo.InvariantCulture, "/{0}/{1}/index/{2}/{3}", "v1.0", text, sPOIndexTypeName, text2);
				string text4 = m_AzureServiceLocation + text3;
				ULS.SendTraceTag(9250398u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.Verbose, "AzureServiceProxy::SubmitDocuments: submitting document : {0}, DocIDString : {1}, operation : {2}, fullUri : {3}", documents[num].DocID, documents[num].DocIDString, documents[num].Operation, text4);
				if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.VerboseEx) || documents[num].IsDocumentTraceEnabled)
				{
					string text5 = string.Empty;
					int num2 = 0;
					if (!string.IsNullOrEmpty(documents[num].CrawlProperties))
					{
						num2 = documents[num].CrawlProperties.Length;
						if (documents[num].CrawlProperties.Contains("spacl"))
						{
							try
							{
								string text6 = documents[num].CrawlProperties.Split(new string[1] { "spacl" }, StringSplitOptions.None)[1];
								text6 = text6.Split(new string[1] { "\"}" }, StringSplitOptions.None)[0];
								text6 = text6.Substring(text6.LastIndexOf('"') + 1);
								if (!string.IsNullOrEmpty(text6))
								{
									text5 = Microsoft.Office.Server.Search.SpAclParser.DecodeSpAcl.GetTransformedSpAcl(Convert.FromBase64String(text6));
								}
							}
							catch (Exception ex)
							{
								ULS.SendTraceTag(7975878u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "AzureServiceProxy::SubmitDocuments: submitting document: Parsing SpAcl. " + ex.Message);
							}
						}
					}
					int num3 = ((documents[num].ParsedContent != null) ? documents[num].ParsedContent.Length : 0);
					ULS.SendTraceTag(7651720u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "AzureServiceProxy::SubmitDocuments: submitting document : {0}, DocIDString : {1}, operation : {2}, fullUri : {3}, crawled properties length : {4}, SPAcl parsed information: {5}, parsed content length: {6}", documents[num].DocID, documents[num].DocIDString, documents[num].Operation, text4, num2, text5, num3);
					TraceDocumentProperties(documents[num].CrawlProperties, string.Format(CultureInfo.InvariantCulture, "AzureServiceProxy::SubmitDocuments: submitting document : {0}, crawl properties : ", new object[1] { documents[num].DocID }));
				}
				if (documents[num].IsDocumentContentTraceEnabled)
				{
					TraceDocumentProperties(documents[num].ParsedContent, string.Format(CultureInfo.InvariantCulture, "AzureServiceProxy::SubmitDocuments: submitting document : {0}, Parsed Content : ", new object[1] { documents[num].DocID }));
				}
				if (documents[num].Operation == 0 || documents[num].Operation == 2)
				{
					string value = "PUT ";
					if (documents[num].Operation == 2)
					{
						value = "PATCH ";
					}
					StringBuilder stringBuilder = new StringBuilder(documents[num].ParsedContent);
					if (stringBuilder.Length > 0)
					{
						stringBuilder[stringBuilder.Length - 1] = ',';
					}
					else
					{
						stringBuilder.Append("{");
					}
					stringBuilder.Append(documents[num].CrawlProperties);
					stringBuilder.Append("}");
					string text7 = stringBuilder.ToString();
					if (m_EncryptionCerts != null)
					{
						text7 = string.Format(CultureInfo.InvariantCulture, "\"{0}\"", new object[1] { Encryptor.EncryptString(text7, m_EncryptionCerts) });
					}
					else if (!allowUnencryptedSubmit)
					{
						ULS.SendTraceTag(7619914u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "AzureServiceProxy::SubmitDocuments: No encryption certificates found and unecrypted submit is not allowed");
						throw new Microsoft.Office.Server.Search.AzureSearchService.AzureException("No encryption certificates found and unecrypted submit is not allowed");
					}
					StringBuilder stringBuilder2 = new StringBuilder(256);
					stringBuilder2.Append(value).Append(text3).Append(" HTTP/1.1\r\n");
					stringBuilder2.Append("Host: ").Append(host).Append("\r\n");
					stringBuilder2.Append("Content-Type: application/json; charset=utf-8\r\n");
					stringBuilder2.Append("X-Priority: ").Append(documents[num].Priority.ToString()).Append("\r\n");
					stringBuilder2.Append("X-Crawler-Id: ").Append(documents[num].DocID.ToString()).Append("\r\n");
					if (!string.IsNullOrEmpty(testId))
					{
						stringBuilder2.Append("X-Test-Id: ").Append(testId).Append("\r\n");
					}
					if (!string.IsNullOrEmpty(correlationID))
					{
						stringBuilder2.Append("X-Correlation-Id: ").Append(correlationID).Append("\r\n");
					}
					if (!string.IsNullOrEmpty(m_ContentFarmId))
					{
						stringBuilder2.Append("X-Farm-Label: ").Append(m_ContentFarmId).Append("\r\n");
					}
					if (!string.IsNullOrEmpty(documents[num].SiteCollectionID))
					{
						stringBuilder2.Append("X-Site-Collection-Id: ").Append(documents[num].SiteCollectionID).Append("\r\n");
					}
					if (!string.IsNullOrEmpty(documents[num].WebID))
					{
						stringBuilder2.Append("X-Web-Id: ").Append(documents[num].WebID).Append("\r\n");
					}
					if (!string.IsNullOrEmpty(documents[num].ListID))
					{
						stringBuilder2.Append("X-List-Id: ").Append(documents[num].ListID).Append("\r\n");
					}
					if (!string.IsNullOrEmpty(documents[num].UniqueID))
					{
						stringBuilder2.Append("X-Unique-Id: ").Append(documents[num].UniqueID).Append("\r\n");
					}
					if (!string.IsNullOrEmpty(documents[num].UserProfileID))
					{
						stringBuilder2.Append("X-User-Profile-Guid: ").Append(documents[num].UserProfileID).Append("\r\n");
					}
					if (!string.IsNullOrEmpty(documents[num].SubmitDateTime) && DateTime.TryParse(documents[num].SubmitDateTime, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal, out var result))
					{
						stringBuilder2.Append("X-Submit-Time: ").Append(result.Ticks.ToString()).Append("\r\n");
					}
					if (!string.IsNullOrEmpty(documents[num].LastModifiedDateTime) && DateTime.TryParse(documents[num].LastModifiedDateTime, CultureInfo.InvariantCulture, DateTimeStyles.AssumeLocal, out var result2))
					{
						stringBuilder2.Append("X-Last-Modified: ").Append(result2.ToUniversalTime().Ticks.ToString()).Append("\r\n");
					}
					stringBuilder2.Append("\r\n");
					stringBuilder2.Append(text7);
					StringContent stringContent = new StringContent(stringBuilder2.ToString(), Encoding.UTF8, "application/http");
					stringContent.Headers.ContentType.Parameters.Add(new NameValueHeaderValue("msgtype", "request"));
					multipartContent.Add(stringContent);
					if (flag)
					{
						StringContent stringContent2 = new StringContent(stringBuilder2.ToString(), Encoding.UTF8, "application/http");
						stringContent2.Headers.ContentType.Parameters.Add(new NameValueHeaderValue("msgtype", "request"));
						multipartContent2.Add(stringContent2);
					}
				}
				else
				{
					if (documents[num].Operation != 1)
					{
						ULS.SendTraceTag(5849296u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "AzureServiceProxy::SubmitDocuments: unknown operation {0}", documents[num].Operation);
						throw new Microsoft.Office.Server.Search.AzureSearchService.AzureException("Unknown operation");
					}
					StringBuilder stringBuilder3 = new StringBuilder(256);
					stringBuilder3.Append("DELETE ").Append(text3).Append(" HTTP/1.1\r\n");
					stringBuilder3.Append("Host: ").Append(host).Append("\r\n");
					stringBuilder3.Append("Content-Type: application/json; charset=utf-8\r\n");
					stringBuilder3.Append("X-Crawler-Id: ").Append(documents[num].DocID.ToString()).Append("\r\n");
					if (!string.IsNullOrEmpty(testId))
					{
						stringBuilder3.Append("X-Test-Id: ").Append(testId).Append("\r\n");
					}
					if (!string.IsNullOrEmpty(m_ContentFarmId))
					{
						stringBuilder3.Append("X-Farm-Label: ").Append(m_ContentFarmId).Append("\r\n");
					}
					stringBuilder3.Append("\r\n");
					StringContent stringContent3 = new StringContent(stringBuilder3.ToString(), Encoding.UTF8, "application/http");
					stringContent3.Headers.ContentType.Parameters.Add(new NameValueHeaderValue("msgtype", "request"));
					multipartContent.Add(stringContent3);
					if (flag)
					{
						StringContent stringContent4 = new StringContent(stringBuilder3.ToString(), Encoding.UTF8, "application/http");
						stringContent4.Headers.ContentType.Parameters.Add(new NameValueHeaderValue("msgtype", "request"));
						multipartContent2.Add(stringContent4);
					}
				}
			}
			if (flag)
			{
				string result3 = multipartContent2.ReadAsStringAsync().Result;
				string path = "C:\\JSONFiles\\raw_batches.txt";
				System.IO.File.AppendAllText(path, "\n\nNEW BATCH\n" + result3);
			}
			List<HttpMessageAux> list2 = null;
			string requestUri = string.Format(CultureInfo.InvariantCulture, "{0}/{1}/batch", new object[2] { m_AzureServiceLocation, "v1.0" });
			HttpRequestMessage httpRequestMessage = new HttpRequestMessage(HttpMethod.Post, requestUri);
			httpRequestMessage.Content = multipartContent;
			HttpRequestMessage httpRequestMessage2 = httpRequestMessage;
			if (!string.IsNullOrEmpty(testId))
			{
				httpRequestMessage2.Headers.Add("X-Test-Id", testId);
			}
			if (!string.IsNullOrEmpty(m_ContentFarmId))
			{
				httpRequestMessage2.Headers.Add("X-Farm-Label", m_ContentFarmId);
			}
			if (string.IsNullOrEmpty(authRealm))
			{
				httpRequestMessage2.Headers.Add("Authorization", "Basic " + Convert.ToBase64String(Encoding.ASCII.GetBytes("crawler:crawler")));
				using HttpClient client = new HttpClient();
				list2 = SubmitDocumentsRequest(client, httpRequestMessage2, documents.Length);
			}
			else
			{
				httpRequestMessage2.Headers.Add("X-RequestTenantId", authRealm);
				HttpClientHandler httpClientHandler = new HttpClientHandler();
				httpClientHandler.Credentials = GetCredentials(authRealm, SPOServiceTenantID);
				httpClientHandler.AllowAutoRedirect = true;
				httpClientHandler.PreAuthenticate = true;
				using HttpClientHandler httpClientHandler2 = httpClientHandler;
				using HttpClient client2 = new HttpClient(httpClientHandler2);
				list2 = SubmitDocumentsRequest(client2, httpRequestMessage2, documents.Length);
			}
			num = 0;
			foreach (HttpMessageAux item in list2)
			{
				if (item.statusCode == HttpStatusCode.Accepted)
				{
					DataContractJsonSerializer dataContractJsonSerializer = new DataContractJsonSerializer(typeof(AzureSubmitResult));
					byte[] bytes = Encoding.UTF8.GetBytes(item.content);
					MemoryStream stream = new MemoryStream(bytes);
					AzureSubmitResult azureSubmitResult = dataContractJsonSerializer.ReadObject(stream) as AzureSubmitResult;
					results[num].OperationID = azureSubmitResult.status;
					results[num].DocErrorID = 0u;
					ULS.SendTraceTag(9250399u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.Verbose, "AzureServiceProxy::SubmitDocuments: successfully submitted : {0}, DocIDString : {1}, operationID : {2}", documents[num].DocID, documents[num].DocIDString, results[num].OperationID);
				}
				else if (item.statusCode == HttpStatusCode.OK && documents[num].Operation == 1)
				{
					results[num].OperationID = string.Empty;
					results[num].DocErrorID = 2147749337u;
					ULS.SendTraceTag(9250400u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.Verbose, "AzureServiceProxy::SubmitDocuments: received HttpStatusCode.OK for delete : {0}, DocIDString : {1}", documents[num].DocID, documents[num].DocIDString);
				}
				else
				{
					if (item.statusCode == (HttpStatusCode)429)
					{
						throw new Microsoft.Office.Server.Search.AzureSearchService.AzureException(HttpStatusCodeToHRESULT(item.statusCode), $"Throttling error while submitting document : {documents[num].DocID.ToString()}");
					}
					if (documents[num].Operation != 1 || item.statusCode != HttpStatusCode.NotFound)
					{
						int num4 = ((documents[num].ParsedContent != null) ? documents[num].ParsedContent.Length : 0);
						int num5 = ((!string.IsNullOrEmpty(documents[num].CrawlProperties)) ? documents[num].CrawlProperties.Length : 0);
						ULS.SendTraceTag(6317836u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "AzureServiceProxy::SubmitDocuments: submit failed for the document: {0}, HTTP status: {1}, parsed content length: {2}, number of documents in batch: {3}, document correlation id: {4}, document crawled properties length: {5}", documents[num].DocID, item.statusCode, num4, documents.Length, documents[num].CorrelationID, num5);
					}
					results[num].OperationID = string.Empty;
					results[num].DocErrorID = HttpStatusCodeToHRESULT(item.statusCode);
					ULS.SendTraceTag(9250401u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.Verbose, "AzureServiceProxy::SubmitDocuments: submit returned : {0}, docid : {1} DocIDString : {2}", item.statusCode, documents[num].DocID, documents[num].DocIDString);
				}
				num++;
			}
		}
		catch (Exception ex2)
		{
			return HandleException(ex2, ref RequestInfo);
		}
		return 0uL;
	}

	private void TraceDocumentProperties(string content, string message, int maxLength = 20000)
	{
		try
		{
			if (!string.IsNullOrEmpty(content))
			{
				int num = 1;
				int num2 = 0;
				while (num2 < content.Length)
				{
					ULS.SendTraceTag(8708629u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "{0} Part {1}: {2}", new object[3]
					{
						message,
						num,
						content.Substring(num2, Math.Min(maxLength, content.Length - num2))
					}));
					num2 += maxLength;
					num++;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8708630u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "AzureServiceProxy::SplitContentByLength Error: {0}", ex.Message);
		}
	}

	private List<HttpMessageAux> SubmitDocumentsRequest(HttpClient client, HttpRequestMessage batchRequest, int numDocs)
	{
		client.Timeout = new TimeSpan(0, 0, 180);
		DateTime utcNow = DateTime.UtcNow;
		HttpResponseMessage result = client.SendAsync(batchRequest).Result;
		string result2 = result.Content.ReadAsStringAsync().Result;
		if (!result.IsSuccessStatusCode)
		{
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.VerboseEx))
			{
				ULS.SendTraceTag(7386178u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.VerboseEx, "AzureServiceProxy::SubmitDocuments: submit failed : response : {0}", result2);
			}
			string text = ParseErrorMessage(result2);
			if (string.IsNullOrEmpty(text))
			{
				ULS.SendTraceTag(6411460u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "AzureServiceProxy::SubmitDocuments: submit failed : status code {0}, submit duration {1} ", result.StatusCode, (DateTime.UtcNow - utcNow).TotalSeconds);
				throw new Microsoft.Office.Server.Search.AzureSearchService.AzureException(HttpStatusCodeToHRESULT(result.StatusCode), result.ReasonPhrase);
			}
			ULS.SendTraceTag(6411461u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "AzureServiceProxy::SubmitDocuments: submit failed : status code {0}, submit duration {1}, parsed error {2}", result.StatusCode, (DateTime.UtcNow - utcNow).TotalSeconds, text);
			throw new Microsoft.Office.Server.Search.AzureSearchService.AzureException(HttpStatusCodeToHRESULT(result.StatusCode), result.ReasonPhrase + " : " + text);
		}
		List<HttpMessageAux> httpMessages = GetHttpMessages(result2);
		if (httpMessages.Count != numDocs)
		{
			ULS.SendTraceTag(6104731u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "AzureServiceProxy::SubmitDocuments: submit failed : number of messages in batch != numExpectedResponses");
			throw new Microsoft.Office.Server.Search.AzureSearchService.AzureException("Parameter mismatch error");
		}
		return httpMessages;
	}

	public ulong GetDocumentsStatus(string authRealm, string SPOServiceTenantID, string[] operationsURLs, out sStatusResult[] results, out sAzureRequestInfo RequestInfo)
	{
		RequestInfo = default(sAzureRequestInfo);
		results = new sStatusResult[operationsURLs.Length];
		try
		{
			Uri uri = new Uri(m_AzureServiceLocation);
			string host = uri.Host;
			MultipartContent multipartContent = new MultipartContent("mixed");
			int num = 0;
			for (num = 0; num < operationsURLs.Length; num++)
			{
				string text = Uri.UnescapeDataString(operationsURLs[num]);
				int num2 = text.IndexOf(host);
				StringBuilder stringBuilder = new StringBuilder(256);
				stringBuilder.Append("GET ").Append(text.Substring(num2 + host.Length, text.Length - (num2 + host.Length))).Append(" HTTP/1.1\r\n");
				stringBuilder.Append("Host: ").Append(host).Append("\r\n");
				stringBuilder.Append("Content-Type: application/json; charset=utf-8\r\n");
				if (!string.IsNullOrEmpty(m_testId))
				{
					stringBuilder.Append("X-Test-Id: ").Append(m_testId).Append("\r\n");
				}
				if (!string.IsNullOrEmpty(m_ContentFarmId))
				{
					stringBuilder.Append("X-Farm-Label: ").Append(m_ContentFarmId).Append("\r\n");
				}
				stringBuilder.Append("\r\n");
				StringContent stringContent = new StringContent(stringBuilder.ToString(), Encoding.UTF8, "application/http");
				stringContent.Headers.ContentType.Parameters.Add(new NameValueHeaderValue("msgtype", "request"));
				multipartContent.Add(stringContent);
			}
			string requestUri = string.Format(CultureInfo.InvariantCulture, "{0}/{1}/batch", new object[2] { m_AzureServiceLocation, "v1.0" });
			HttpRequestMessage httpRequestMessage = new HttpRequestMessage(HttpMethod.Post, requestUri);
			httpRequestMessage.Content = multipartContent;
			HttpRequestMessage httpRequestMessage2 = httpRequestMessage;
			if (!string.IsNullOrEmpty(m_testId))
			{
				httpRequestMessage2.Headers.Add("X-Test-Id", m_testId);
			}
			if (!string.IsNullOrEmpty(m_ContentFarmId))
			{
				httpRequestMessage2.Headers.Add("X-Farm-Label", m_ContentFarmId);
			}
			List<HttpMessageAux> list = null;
			if (string.IsNullOrEmpty(authRealm))
			{
				httpRequestMessage2.Headers.Add("Authorization", "Basic " + Convert.ToBase64String(Encoding.ASCII.GetBytes("crawler:crawler")));
				using HttpClient client = new HttpClient();
				list = CheckStatusRequest(client, httpRequestMessage2, operationsURLs.Length);
			}
			else
			{
				httpRequestMessage2.Headers.Add("X-RequestTenantId", authRealm);
				HttpClientHandler httpClientHandler = new HttpClientHandler();
				httpClientHandler.Credentials = GetCredentials(authRealm, SPOServiceTenantID);
				httpClientHandler.AllowAutoRedirect = true;
				httpClientHandler.PreAuthenticate = true;
				using HttpClientHandler httpClientHandler2 = httpClientHandler;
				using HttpClient client2 = new HttpClient(httpClientHandler2);
				list = CheckStatusRequest(client2, httpRequestMessage2, operationsURLs.Length);
			}
			num = 0;
			foreach (HttpMessageAux item in list)
			{
				if (item.statusCode == HttpStatusCode.OK)
				{
					DataContractJsonSerializer dataContractJsonSerializer = new DataContractJsonSerializer(typeof(AzureMetadata));
					byte[] bytes = Encoding.UTF8.GetBytes(item.content);
					MemoryStream stream = new MemoryStream(bytes);
					AzureMetadata azureMetadata = dataContractJsonSerializer.ReadObject(stream) as AzureMetadata;
					if (azureMetadata.status == "Processing")
					{
						results[num].Status = 1u;
					}
					else if (azureMetadata.status == "Indexed")
					{
						results[num].Status = 2u;
					}
					else if (azureMetadata.status == "Failed")
					{
						results[num].Status = 3u;
						if (azureMetadata.error.message.Length > 200)
						{
							results[num].ErrorMessage = azureMetadata.error.message.Substring(0, 200);
						}
						else
						{
							results[num].ErrorMessage = azureMetadata.error.message;
						}
					}
					else
					{
						ULS.SendTraceTag(6037923u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "AzureServiceProxy::GetDocumentsStatus: Unknown status {0} returned for url {1}", azureMetadata.status, operationsURLs[num]);
						results[num].Status = 0u;
					}
				}
				else if (item.statusCode == HttpStatusCode.NotFound)
				{
					ULS.SendTraceTag(7651721u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "AzureServiceProxy::GetDocumentsStatus: Error StatusCode HttpStatusCode.NotFound returned for url {0}. Marking document as lost", operationsURLs[num]);
					results[num].Status = 0u;
				}
				else if (item.statusCode == (HttpStatusCode)429)
				{
					ULS.SendTraceTag(7999840u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "AzureServiceProxy::GetDocumentsStatus: Error StatusCode {0} (throttling) returned for url {1}", item.statusCode, operationsURLs[num]);
					results[num].Status = 5u;
				}
				else
				{
					ULS.SendTraceTag(6317837u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "AzureServiceProxy::GetDocumentsStatus: Error StatusCode {0} returned for url {1}", item.statusCode, operationsURLs[num]);
					results[num].Status = 4u;
				}
				num++;
			}
		}
		catch (Exception ex)
		{
			return HandleException(ex, ref RequestInfo);
		}
		return 0uL;
	}

	private List<HttpMessageAux> CheckStatusRequest(HttpClient client, HttpRequestMessage batchRequest, int numDocs)
	{
		client.Timeout = new TimeSpan(0, 0, 180);
		HttpResponseMessage result = client.SendAsync(batchRequest).Result;
		if (!result.IsSuccessStatusCode)
		{
			ULSTraceLevel level = ULSTraceLevel.High;
			if (result.StatusCode == (HttpStatusCode)429)
			{
				level = ULSTraceLevel.VerboseEx;
			}
			ULS.SendTraceTag(6411462u, ULSCat.msoulscat_SEARCH_AzurePI, level, "AzureServiceProxy::GetDocumentsStatus: submit failed : status code {0}", result.StatusCode);
			throw new Microsoft.Office.Server.Search.AzureSearchService.AzureException(HttpStatusCodeToHRESULT(result.StatusCode), "Check Status Error");
		}
		string result2 = result.Content.ReadAsStringAsync().Result;
		List<HttpMessageAux> httpMessages = GetHttpMessages(result2);
		if (httpMessages.Count != numDocs)
		{
			ULS.SendTraceTag(6375193u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "AzureServiceProxy::GetDocumentsStatus: submit failed : number of messages in batch != operationsURLs.Length");
			throw new Microsoft.Office.Server.Search.AzureSearchService.AzureException("Parameter mismatch error");
		}
		return httpMessages;
	}

	private string ParseErrorMessage(string stringResult)
	{
		string text = "\"exceptionMessage\":\"";
		int num = stringResult.IndexOf(text);
		if (num == -1)
		{
			return string.Empty;
		}
		num += text.Length;
		int num2 = stringResult.IndexOf("\"", num);
		if (num2 == -1)
		{
			return string.Empty;
		}
		return stringResult.Substring(num, num2 - num);
	}

	private ICredentials GetCredentials(string realm, string SPOServiceTenantID)
	{
		ICredentials credentials = null;
		if ("systemtenant".Equals(SPOServiceTenantID, StringComparison.OrdinalIgnoreCase))
		{
			using (new SPServiceContextScope(SPServiceContext.GetContext(SPServiceApplicationProxyGroup.Default, new SPSiteSubscriptionIdentifier(SPSiteSubscriptionIdentifier.Default))))
			{
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					credentials = SPOAuth2BearerCredentials.Create(SPIdentityContext.SystemTenant, null, realm);
				});
			}
		}
		else
		{
			Guid result;
			SPServiceContext context = SPServiceContext.GetContext(siteSubscriptionId: (string.IsNullOrEmpty(SPOServiceTenantID) || !Guid.TryParse(SPOServiceTenantID, out result)) ? new SPSiteSubscriptionIdentifier(SPSiteSubscriptionIdentifier.Default) : new SPSiteSubscriptionIdentifier(result), serviceApplicationProxyGroup: SPServiceApplicationProxyGroup.Default);
			using (new SPServiceContextScope(context))
			{
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					credentials = SPOAuth2BearerCredentials.Create(null, realm);
				});
			}
		}
		return credentials;
	}

	private IEnumerable<X509Certificate2> GetCerts(string portalURL, string realm)
	{
		try
		{
			using ClientContext clientContext = GetAppClientContext(portalURL, realm);
			CertificateService certificateService = new CertificateService(clientContext);
			IEnumerable<byte[]> source = certificateService.ValidContentEncryptionCertificates();
			clientContext.ExecuteQuery();
			IList<byte[]> list = source.ToList();
			if (list.Count == 0)
			{
				ULS.SendTraceTag(7619915u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "No encryption certificates returned from cert server {0} for realm {1}, documents will be send unencrypted (if unecrypted submit is allowed)", portalURL, realm);
				return null;
			}
			List<X509Certificate2> list2 = new List<X509Certificate2>(list.Count);
			foreach (byte[] item in list)
			{
				X509Certificate2 x509Certificate = new X509Certificate2();
				x509Certificate.Import(item);
				list2.Add(x509Certificate);
			}
			return list2;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6848585u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "AzureServiceProxy::GetCerts caught AggregateException: {0} ", ex.Message);
		}
		ULS.SendTraceTag(7619916u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "AzureServiceProxy::GetCerts: Failed to get encryption certificates from cert server {0} for realm {1}, documents will be send unencrypted (if unecrypted submit is allowed)", portalURL, realm);
		return null;
	}

	private void GetAzureTenantInfo(string portalURL, string realm, out string returnPropertyValue, string propertyName)
	{
		returnPropertyValue = string.Empty;
		try
		{
			using ClientContext clientContext = GetAppClientContext(portalURL, realm);
			PushTenantManager pushTenantManager = new PushTenantManager(clientContext);
			PushTenantServiceInfo pushServiceInfo = pushTenantManager.GetPushServiceInfo();
			pushServiceInfo.Retrieve(propertyName);
			clientContext.ExecuteQuery();
			if (propertyName.Equals("EndpointAddress"))
			{
				Uri uri = new Uri(pushServiceInfo.EndpointAddress);
				returnPropertyValue = uri.AbsoluteUri;
				if (!string.IsNullOrEmpty(returnPropertyValue) && returnPropertyValue[returnPropertyValue.Length - 1] == '/')
				{
					returnPropertyValue = returnPropertyValue.Substring(0, returnPropertyValue.Length - 1);
				}
			}
			if (propertyName.Equals("ServiceProperties") && pushServiceInfo.ServiceProperties != null && pushServiceInfo.ServiceProperties.Keys != null && pushServiceInfo.ServiceProperties.Keys.Contains("SearchContentService_ContentFarmId"))
			{
				returnPropertyValue = (string)pushServiceInfo.ServiceProperties["SearchContentService_ContentFarmId"];
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8197520u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "AzureServiceProxy::GetAzureTenantInfo caught AggregateException: {0}, unable to get {1}, submit is blocked ", ex.Message, propertyName);
			throw new Microsoft.Office.Server.Search.AzureSearchService.AzureException("AzurePlugin was not able to get Tenant Info from configuration server");
		}
	}

	public ClientContext GetAppClientContext(string siteUrl, string realm)
	{
		SPServiceContext context = SPServiceContext.Current ?? SPServiceContext.GetContext(SPServiceApplicationProxyGroup.Default, SPSiteSubscriptionIdentifier.Default);
		using (new SPServiceContextScope(context))
		{
			ClientContext clientContext = new ClientContext(siteUrl);
			ICredentials credentials = null;
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				credentials = SPOAuth2BearerCredentials.Create(null, realm);
			});
			clientContext.Credentials = credentials;
			clientContext.FormDigestHandlingEnabled = false;
			clientContext.ExecutingWebRequest += delegate(object sndr, WebRequestEventArgs request)
			{
				request.WebRequestExecutor.RequestHeaders.Add(HttpRequestHeader.Authorization, "Bearer");
				request.WebRequestExecutor.WebRequest.PreAuthenticate = true;
			};
			return clientContext;
		}
	}

	public ulong ConvertBLOB2String(byte[] blob, out string output, out sAzureRequestInfo RequestInfo)
	{
		output = string.Empty;
		RequestInfo = default(sAzureRequestInfo);
		try
		{
			output = Convert.ToBase64String(blob);
		}
		catch (Exception ex)
		{
			return HandleException(ex, ref RequestInfo);
		}
		return 0uL;
	}

	public ulong SerializeString(string input, out string output, out sAzureRequestInfo RequestInfo)
	{
		output = string.Empty;
		RequestInfo = default(sAzureRequestInfo);
		try
		{
			JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
			output = javaScriptSerializer.Serialize(input);
		}
		catch (Exception ex)
		{
			return HandleException(ex, ref RequestInfo);
		}
		return 0uL;
	}

	private uint HttpStatusCodeToHRESULT(HttpStatusCode statusCode)
	{
		switch (statusCode)
		{
		case HttpStatusCode.MovedPermanently:
		case HttpStatusCode.Found:
			return 2147749327u;
		case HttpStatusCode.Unauthorized:
		case HttpStatusCode.Forbidden:
			return 2147749333u;
		case HttpStatusCode.BadRequest:
			return 2147749335u;
		case HttpStatusCode.Conflict:
			return 2147749336u;
		case HttpStatusCode.NotFound:
			return 2147749337u;
		case HttpStatusCode.RequestTimeout:
			return 2147749338u;
		case HttpStatusCode.InternalServerError:
			return 2147749327u;
		case (HttpStatusCode)429:
			return 2147749329u;
		default:
			return 2147749327u;
		}
	}

	private ulong HandleException(Exception ex, ref sAzureRequestInfo RequestInfo)
	{
		uint num = 0u;
		if (ex is Microsoft.Office.Server.Search.AzureSearchService.AzureException)
		{
			RequestInfo.ErrorDescription = "AzureException " + ex.Message;
			Microsoft.Office.Server.Search.AzureSearchService.AzureException ex2 = (Microsoft.Office.Server.Search.AzureSearchService.AzureException)ex;
			num = ex2.ExceptionCode;
		}
		if (ex != null)
		{
			ULSTraceLevel level = ULSTraceLevel.High;
			if (num == 429)
			{
				level = ULSTraceLevel.VerboseEx;
			}
			ULS.SendTraceTag(6317838u, ULSCat.msoulscat_SEARCH_AzurePI, level, "AzureServiceProxy caught Exception: *** {0} ***", ex.ToString());
		}
		if (ex is Microsoft.Office.Server.Search.AzureSearchService.AzureException)
		{
			return num;
		}
		if (ex is AggregateException)
		{
			StringBuilder completeMessage = new StringBuilder();
			Exception innerException = GetInnerException(ex, 0, ref completeMessage);
			ULS.SendTraceTag(6411463u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "AzureServiceProxy caught AggregateException: *** {0} ***", completeMessage);
			if (!(innerException is WebException))
			{
				RequestInfo.ErrorDescription = "AggregateException " + completeMessage;
				return (ulong)innerException.HResult;
			}
			ex = innerException;
		}
		if (ex is WebException)
		{
			WebException ex3 = (WebException)ex;
			RequestInfo.ErrorDescription = "WebException: " + ex3.Status.ToString() + "; " + ex3.Message;
			switch (ex3.Status)
			{
			case WebExceptionStatus.ProtocolError:
			{
				HttpWebResponse httpWebResponse = (HttpWebResponse)ex3.Response;
				RequestInfo.ErrorDescription = "WebException : HttpStatusCode " + httpWebResponse.StatusCode.ToString() + "; " + ex3.Message;
				return HttpStatusCodeToHRESULT(httpWebResponse.StatusCode);
			}
			case WebExceptionStatus.Timeout:
				return 2147749338uL;
			case WebExceptionStatus.NameResolutionFailure:
				return 2147749339uL;
			case WebExceptionStatus.ConnectFailure:
				return 2147749340uL;
			case WebExceptionStatus.RequestCanceled:
				return 2147749340uL;
			default:
				return 2147749327uL;
			}
		}
		RequestInfo.ErrorDescription = "Unknown Error " + ex.Message;
		return 2147749327uL;
	}

	private Exception GetInnerException(Exception ex, int level, ref StringBuilder completeMessage)
	{
		completeMessage.Append("  (" + level + ") " + ex.Message);
		if (ex.InnerException == null || level == 5)
		{
			return ex;
		}
		return GetInnerException(ex.InnerException, level + 1, ref completeMessage);
	}

	private static List<HttpMessageAux> GetHttpMessages(string input)
	{
		int num = 38;
		List<HttpMessageAux> list = new List<HttpMessageAux>();
		if (input.Length < num)
		{
			return list;
		}
		string text = input.Substring(0, num);
		int num2 = num;
		while (num2 < input.Length)
		{
			int num3 = input.IndexOf(text, num2);
			if (num3 == -1)
			{
				break;
			}
			string text2 = input.Substring(num2, num3 - num2);
			HttpMessageAux httpMessageAux = new HttpMessageAux();
			httpMessageAux.statusCode = GetHttpStatusCode(text2);
			if (httpMessageAux.statusCode == HttpStatusCode.OK || httpMessageAux.statusCode == HttpStatusCode.Accepted)
			{
				int num4 = text2.IndexOf("{");
				httpMessageAux.content = text2.Substring(num4, text2.Length - num4 - 1);
			}
			list.Add(httpMessageAux);
			num2 = num3 + text.Length;
		}
		return list;
	}

	private static HttpStatusCode GetHttpStatusCode(string input)
	{
		int num = input.IndexOf("HTTP/1.1 200");
		if (num != -1)
		{
			return HttpStatusCode.OK;
		}
		int num2 = input.IndexOf("HTTP/1.1 201");
		if (num2 != -1)
		{
			return HttpStatusCode.Created;
		}
		int num3 = input.IndexOf("HTTP/1.1 202");
		if (num3 != -1)
		{
			return HttpStatusCode.Accepted;
		}
		int num4 = input.IndexOf("HTTP/1.1 401");
		if (num4 != -1)
		{
			return HttpStatusCode.Unauthorized;
		}
		int num5 = input.IndexOf("HTTP/1.1 403");
		if (num5 != -1)
		{
			return HttpStatusCode.Forbidden;
		}
		int num6 = input.IndexOf("HTTP/1.1 404");
		if (num6 != -1)
		{
			return HttpStatusCode.NotFound;
		}
		int num7 = input.IndexOf("HTTP/1.1 406");
		if (num7 != -1)
		{
			return HttpStatusCode.NotAcceptable;
		}
		int num8 = input.IndexOf("HTTP/1.1 408");
		if (num8 != -1)
		{
			return HttpStatusCode.RequestTimeout;
		}
		int num9 = input.IndexOf("HTTP/1.1 500");
		if (num9 != -1)
		{
			return HttpStatusCode.InternalServerError;
		}
		int num10 = input.IndexOf("HTTP/1.1 429");
		if (num10 != -1)
		{
			return (HttpStatusCode)429;
		}
		int num11 = input.IndexOf("HTTP/1.1 413");
		if (num11 != -1)
		{
			return HttpStatusCode.RequestEntityTooLarge;
		}
		ULS.SendTraceTag(6375194u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "AzureServiceProxy::GetHttpStatusCode: Unknown HttpStatusCode : {0}", input);
		return HttpStatusCode.Unused;
	}

	public ulong FileTimeToDateTime(long fileTime, out string dateTime, out sAzureRequestInfo RequestInfo)
	{
		dateTime = string.Empty;
		RequestInfo = default(sAzureRequestInfo);
		try
		{
			dateTime = DateTime.FromFileTime(fileTime).ToString("yyyy-MM-ddTHH:mm:sszzz", DateTimeFormatInfo.InvariantInfo);
		}
		catch (Exception ex)
		{
			return HandleException(ex, ref RequestInfo);
		}
		return 0uL;
	}
}
