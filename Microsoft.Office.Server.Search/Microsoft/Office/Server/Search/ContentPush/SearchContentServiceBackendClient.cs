using System;
using System.Collections.Generic;
using System.Globalization;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.ContentProcessing.Util;

namespace Microsoft.Office.Server.Search.ContentPush;

public class SearchContentServiceBackendClient : IDisposable
{
	private class BackendClientLock
	{
	}

	private class HttpClientLock
	{
	}

	private static readonly Dictionary<Guid, SearchContentServiceBackendClient> backendClients = new Dictionary<Guid, SearchContentServiceBackendClient>();

	private static readonly object backendClientsLock = new BackendClientLock();

	private HttpClientHandler handler;

	private HttpClient httpClient;

	private object httpClientLock = new HttpClientLock();

	public static SearchContentServiceBackendClient Get(SearchServiceApplication ssa)
	{
		if (ssa == null)
		{
			throw new ArgumentNullException("ssa", "SearchContentServiceBackendClient must be attached to an Search Service Application");
		}
		lock (backendClientsLock)
		{
			SearchContentServiceBackendClient value = null;
			if (backendClients.TryGetValue(ssa.Id, out value))
			{
				return value;
			}
			value = new SearchContentServiceBackendClient(ssa);
			backendClients.Add(ssa.Id, value);
			return value;
		}
	}

	public static SearchContentServiceBackendClient Get(Guid ssaId)
	{
		lock (backendClientsLock)
		{
			SearchContentServiceBackendClient value = null;
			if (backendClients.TryGetValue(ssaId, out value))
			{
				return value;
			}
			SearchServiceApplication application = SearchServiceApplication.GetApplication(ssaId);
			value = new SearchContentServiceBackendClient(application);
			backendClients.Add(ssaId, value);
			return value;
		}
	}

	private SearchContentServiceBackendClient(SearchServiceApplication ssa)
	{
		string stringProperty = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetStringProperty(ssa, "SearchContentService_Endpoint", "");
		string stringProperty2 = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetStringProperty(ssa, "SearchContentService_ServiceTenant", "");
		string stringProperty3 = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetStringProperty(ssa, "SearchContentService_ContentFarmId", "");
		ICredentials credentials = SearchContentServiceClientHelper.GetCredentials(null, stringProperty2);
		handler = new HttpClientHandler();
		handler.Credentials = credentials;
		handler.AllowAutoRedirect = true;
		handler.PreAuthenticate = true;
		httpClient = new HttpClient(handler);
		httpClient.Timeout = TimeSpan.FromMinutes(2.0);
		httpClient.BaseAddress = new Uri(stringProperty);
		httpClient.DefaultRequestHeaders.Accept.Clear();
		httpClient.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
		if (!string.IsNullOrEmpty(stringProperty3))
		{
			httpClient.DefaultRequestHeaders.Add("X-Farm-Label", stringProperty3);
		}
	}

	public void AddTenantIdMapping(string realm, string tenantId)
	{
		string text = string.Format(CultureInfo.InvariantCulture, "{{ \"realm\": \"{0}\", \"tenantId\": \"{1}\" }}", new object[2] { realm, tenantId });
		using StringContent content = new StringContent(text, Encoding.UTF8, "application/json");
		lock (httpClientLock)
		{
			using HttpResponseMessage httpResponseMessage = httpClient.PostAsync("/admin/tenantidmapping", content).Result;
			ULS.SendTraceTag(7692571u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchContentService AddTenantIdMapping {0} -> {1}: {2}", text, httpResponseMessage.StatusCode, httpResponseMessage.ReasonPhrase);
			httpResponseMessage.EnsureSuccessStatusCode();
		}
	}

	public void Dispose()
	{
		Dispose(disposing: true);
		GC.SuppressFinalize(this);
	}

	protected virtual void Dispose(bool disposing)
	{
		if (disposing)
		{
			HttpClient httpClient;
			HttpClientHandler httpClientHandler;
			lock (httpClientLock)
			{
				httpClient = this.httpClient;
				this.httpClient = null;
				httpClientHandler = handler;
				handler = null;
			}
			httpClient?.Dispose();
			httpClientHandler?.Dispose();
		}
	}
}
