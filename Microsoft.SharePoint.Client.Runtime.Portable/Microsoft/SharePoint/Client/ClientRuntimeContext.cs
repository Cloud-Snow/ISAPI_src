using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Linq.Expressions;
using System.Net;
using System.Reflection;
using System.Threading.Tasks;

namespace Microsoft.SharePoint.Client;

public class ClientRuntimeContext : IDisposable
{
	private string m_url;

	private string m_applicationName = ".NET Library";

	private string m_clientTag;

	private bool m_disableReturnValueCache;

	private bool m_validateOnClient = true;

	private ClientAuthenticationMode m_authenticationMode;

	private ICredentials m_credentials;

	private ClientRequest m_request;

	private bool m_bProcessingResponse;

	private int m_requestTimeout = 180000;

	private Dictionary<string, object> m_staticObjects;

	private Dictionary<long, ObjectPath> m_objectPaths = new Dictionary<long, ObjectPath>();

	private ClientQueryProvider m_queryProvider;

	internal static Version[] s_supportedSchemaVersions = new Version[2]
	{
		ClientSchemaVersions.CurrentVersion,
		ClientSchemaVersions.Version14
	};

	private Version m_serverSchemaVersion;

	private Version m_serverLibraryVersion;

	private Version m_requestSchemaVersion;

	private string m_traceCorrelationId;

	private string m_traceCorrelationIdToServer;

	private Dictionary<string, ChunkStreamBuilder> m_streamsFromServer;

	protected internal virtual string ServiceRelativeUrl => "_vti_bin/client.svc/ProcessQuery";

	public string Url => m_url;

	public string ApplicationName
	{
		get
		{
			return m_applicationName;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			if (value.Length > 128)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_applicationName = value;
		}
	}

	public string ClientTag
	{
		get
		{
			return m_clientTag;
		}
		set
		{
			if (value != null && value.Length > 32)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_clientTag = value;
		}
	}

	public bool DisableReturnValueCache
	{
		get
		{
			return m_disableReturnValueCache;
		}
		set
		{
			m_disableReturnValueCache = value;
		}
	}

	public bool ValidateOnClient
	{
		get
		{
			return m_validateOnClient;
		}
		set
		{
			m_validateOnClient = value;
		}
	}

	public ClientAuthenticationMode AuthenticationMode
	{
		get
		{
			return m_authenticationMode;
		}
		set
		{
			m_authenticationMode = value;
		}
	}

	public ICredentials Credentials
	{
		get
		{
			return m_credentials;
		}
		set
		{
			m_credentials = value;
		}
	}

	public ClientRequest PendingRequest
	{
		get
		{
			if (m_request == null)
			{
				m_request = new ClientRequest(this);
			}
			return m_request;
		}
	}

	public bool HasPendingRequest
	{
		get
		{
			if (m_request != null)
			{
				return m_request.LastAction != null;
			}
			return false;
		}
	}

	internal bool ProcessingResponse
	{
		get
		{
			return m_bProcessingResponse;
		}
		set
		{
			m_bProcessingResponse = value;
		}
	}

	public object Tag { get; set; }

	public int RequestTimeout
	{
		get
		{
			return m_requestTimeout;
		}
		set
		{
			if (value > 0 || value == -1)
			{
				m_requestTimeout = value;
				return;
			}
			throw new ArgumentOutOfRangeException("value");
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Dictionary<string, object> StaticObjects
	{
		get
		{
			if (m_staticObjects == null)
			{
				m_staticObjects = new Dictionary<string, object>();
			}
			return m_staticObjects;
		}
	}

	internal Dictionary<long, ObjectPath> ObjectPaths => m_objectPaths;

	internal ClientQueryProvider QueryProvider
	{
		get
		{
			if (m_queryProvider == null)
			{
				m_queryProvider = new ClientQueryProvider();
			}
			return m_queryProvider;
		}
	}

	public Version ServerSchemaVersion
	{
		get
		{
			if (m_serverSchemaVersion == null)
			{
				throw new PropertyOrFieldNotInitializedException(Resources.GetString("NamedPropertyHasNotBeenInitialized", "ServerSchemaVersion"));
			}
			return m_serverSchemaVersion;
		}
		internal set
		{
			m_serverSchemaVersion = value;
		}
	}

	public Version ServerLibraryVersion
	{
		get
		{
			if (m_serverLibraryVersion == null)
			{
				throw new PropertyOrFieldNotInitializedException(Resources.GetString("NamedPropertyHasNotBeenInitialized", "ServerLibraryVersion"));
			}
			return m_serverLibraryVersion;
		}
		internal set
		{
			m_serverLibraryVersion = value;
		}
	}

	public Version RequestSchemaVersion
	{
		get
		{
			if (m_requestSchemaVersion == null)
			{
				return ClientSchemaVersions.CurrentVersion;
			}
			return m_requestSchemaVersion;
		}
		set
		{
			m_requestSchemaVersion = value;
		}
	}

	public string TraceCorrelationId
	{
		get
		{
			if (!string.IsNullOrEmpty(m_traceCorrelationIdToServer))
			{
				return m_traceCorrelationIdToServer;
			}
			return m_traceCorrelationId;
		}
		set
		{
			if (!string.IsNullOrEmpty(value))
			{
				m_traceCorrelationIdToServer = new Guid(value).ToString("D");
			}
			else
			{
				m_traceCorrelationIdToServer = value;
			}
		}
	}

	public event EventHandler<WebRequestEventArgs> ExecutingWebRequest;

	public event EventHandler<WebRequestErrorEventArgs> WebRequestError;

	protected ClientRuntimeContext(string webFullUrl)
	{
		if (webFullUrl == null)
		{
			throw new ArgumentNullException("webFullUrl");
		}
		if (!webFullUrl.StartsWith("http://", StringComparison.OrdinalIgnoreCase) && !webFullUrl.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
		{
			throw new ArgumentException();
		}
		m_url = webFullUrl;
	}

	protected virtual void OnExecutingWebRequest(WebRequestEventArgs args)
	{
		if (args != null && args.WebRequest != null)
		{
			if (!string.IsNullOrEmpty(m_traceCorrelationIdToServer))
			{
				args.WebRequest.Headers["SPResponseGuid"] = m_traceCorrelationIdToServer;
			}
			if (!string.IsNullOrEmpty(ClientTag))
			{
				args.WebRequest.Headers["X-ClientService-ClientTag"] = ClientTag;
			}
		}
		this.ExecutingWebRequest?.Invoke(this, args);
	}

	protected internal async Task OnExecutingWebRequestAsync(WebRequestEventArgs args)
	{
		if (args != null && Credentials is SharePointOnlineCredentials spoCredentials)
		{
			Task<AuthenticationResult> authResultTask = spoCredentials.AuthenticateAsync(args.WebRequest.RequestUri, useCache: true);
			AuthenticationResult authResult = await authResultTask.ConfigureAwait(continueOnCapturedContext: false);
			if (args.WebRequest.SupportsCookieContainer)
			{
				args.WebRequest.CookieContainer = authResult.CookieContainer;
			}
			else
			{
				args.WebRequest.Headers[HttpRequestHeader.Cookie] = authResult.CookieContainer.GetCookieHeader(args.WebRequest.RequestUri);
			}
		}
		OnExecutingWebRequest(args);
		if (args != null)
		{
			Task task = args.DeferralTask;
			if (task != null)
			{
				await task.ConfigureAwait(continueOnCapturedContext: false);
			}
		}
	}

	public virtual Task ExecuteQueryAsync()
	{
		ClientRequest request = SetPendingRequestToBeExecuted();
		return ExecuteQueryAsync(request);
	}

	protected Task ExecuteQueryAsync(ClientRequest request)
	{
		return request.ExecuteQuery();
	}

	protected ClientRequest SetPendingRequestToBeExecuted()
	{
		ClientRequest pendingRequest = PendingRequest;
		m_request = null;
		return pendingRequest;
	}

	public T CastTo<T>(ClientObject obj) where T : ClientObject
	{
		if (obj == null)
		{
			throw new ArgumentNullException("obj");
		}
		ClientAction.CheckActionParameterInContext(this, obj);
		Type typeFromHandle = typeof(T);
		if (!ClientUtility.IsAssignableFrom(typeof(ClientObject), typeFromHandle))
		{
			throw new ArgumentException();
		}
		if (obj.Context != this)
		{
			throw new InvalidOperationException();
		}
		T result;
		if (ClientUtility.IsAssignableFrom(typeFromHandle, obj.GetType()))
		{
			result = (T)Activator.CreateInstance(typeFromHandle, this, obj.Path);
			result.SetObjectDataFrom(obj);
			return result;
		}
		if (obj.ObjectData.AssociatedObject != null && ClientUtility.IsAssignableFrom(typeFromHandle, obj.ObjectData.AssociatedObject.GetType()))
		{
			result = (T)Activator.CreateInstance(typeFromHandle, this, obj.Path);
			result.SetObjectDataFrom(obj);
			return result;
		}
		if (!ClientUtility.IsAssignableFrom(obj.GetType(), typeFromHandle))
		{
			throw ClientUtility.CreateArgumentException("type");
		}
		if (obj.ObjectData.AssociatedObject != null && !ClientUtility.IsAssignableFrom(obj.ObjectData.AssociatedObject.GetType(), typeFromHandle))
		{
			throw ClientUtility.CreateArgumentException("type");
		}
		result = (T)Activator.CreateInstance(typeFromHandle, this, obj.Path);
		result.SetObjectDataFrom(obj);
		object obj2 = null;
		obj2 = ((obj.ObjectData.AssociatedObject != null) ? obj.ObjectData.AssociatedObject : obj);
		if (obj2 != null)
		{
			List<string> list = new List<string>();
			Dictionary<string, object> queryIdToObjectMap = PendingRequest.QueryIdToObjectMap;
			foreach (KeyValuePair<string, object> item in queryIdToObjectMap)
			{
				if (object.ReferenceEquals(item.Value, obj2))
				{
					list.Add(item.Key);
				}
			}
			foreach (string item2 in list)
			{
				queryIdToObjectMap[item2] = result;
			}
			obj.ObjectData.AssociatedObject = result;
		}
		return result;
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public void AddQuery(ClientAction query)
	{
		if (query == null)
		{
			throw new ArgumentNullException("query");
		}
		PendingRequest.AddQuery(query);
	}

	internal void AddObjectToQueryCleanupList(ClientObject obj)
	{
		PendingRequest.AddObjectToQueryCleanupList(obj);
	}

	internal void AddObjectPath(ObjectPath path)
	{
		m_objectPaths[path.Id] = path;
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public void AddQueryIdAndResultObject(long id, object obj)
	{
		if (obj == null)
		{
			throw new ArgumentNullException("obj");
		}
		PendingRequest.AddQueryIdAndResultObject(id, obj);
	}

	public object ParseObjectFromJsonString(string json)
	{
		if (string.IsNullOrEmpty(json))
		{
			return null;
		}
		StringReader stringReader = new StringReader(json);
		JsonReader jsonReader = new JsonReader(stringReader, this);
		object result = jsonReader.ReadObject();
		jsonReader.Dispose();
		stringReader.Dispose();
		return result;
	}

	public static async Task AddClientTypeAssemblyAsync(Assembly assembly)
	{
		if ((object)assembly == null)
		{
			throw new ArgumentNullException("assembly");
		}
		if (assembly.GetCustomAttribute<ClientTypeAssemblyAttribute>() != null)
		{
			await ScriptTypeMap.EnsureInitedAsync().ConfigureAwait(continueOnCapturedContext: false);
			ScriptTypeMap.AddClientProxyAssembly(assembly);
		}
	}

	public virtual HttpWebRequest GetWebRequest(Uri url)
	{
		if (url == null)
		{
			throw new ArgumentNullException("url");
		}
		HttpWebRequest httpWebRequest = WebRequest.CreateHttp(url);
		if (Credentials != null || AuthenticationMode != ClientAuthenticationMode.Anonymous)
		{
			httpWebRequest.Headers["X-RequestForceAuthentication"] = "true";
		}
		if (AuthenticationMode == ClientAuthenticationMode.Default && Credentials == null)
		{
			httpWebRequest.UseDefaultCredentials = true;
		}
		if (Credentials != null)
		{
			if (!(Credentials is SharePointOnlineCredentials))
			{
				httpWebRequest.Credentials = Credentials;
			}
			else
			{
				httpWebRequest.Headers["X-FORMS_BASED_AUTH_ACCEPTED"] = "f";
			}
		}
		PlatformService.Instance.InitWebRequest(this, httpWebRequest);
		return httpWebRequest;
	}

	protected internal virtual void OnWebRequestError(WebRequestErrorEventArgs e)
	{
		if (e == null)
		{
			throw new ArgumentNullException("e");
		}
		if (Credentials is SharePointOnlineCredentials sharePointOnlineCredentials && e.WebException != null && e.WebException.Response != null && e.WebException.Response is HttpWebResponse httpWebResponse && (httpWebResponse.StatusCode == HttpStatusCode.Unauthorized || httpWebResponse.StatusCode == HttpStatusCode.Forbidden))
		{
			sharePointOnlineCredentials.InvalidCache(e.WebRequest.RequestUri);
		}
		this.WebRequestError?.Invoke(this, e);
	}

	public void Load<T>(T clientObject, params Expression<Func<T, object>>[] retrievals) where T : ClientObject
	{
		if (clientObject == null)
		{
			throw new ArgumentNullException("clientObject");
		}
		ClientAction.CheckActionParameterInContext(this, clientObject);
		DataRetrieval.Load(clientObject, retrievals);
	}

	public IEnumerable<T> LoadQuery<T>(ClientObjectCollection<T> clientObjects) where T : ClientObject
	{
		if (clientObjects == null)
		{
			throw new ArgumentNullException("clientObjects");
		}
		ClientAction.CheckActionParameterInContext(this, clientObjects);
		ClientQueryableResult<T> clientQueryableResult = new ClientQueryableResult<T>();
		ClientQueryInternal clientQueryInternal = new ClientQueryInternal(clientObjects, null, subQuery: false, null);
		clientQueryInternal.ChildItemQuery.SelectAllProperties();
		clientObjects.Context.AddQueryIdAndResultObject(clientQueryInternal.Id, clientQueryableResult);
		clientObjects.Context.AddQuery(clientQueryInternal);
		return clientQueryableResult;
	}

	public IEnumerable<T> LoadQuery<T>(IQueryable<T> clientObjects) where T : ClientObject
	{
		if (clientObjects == null)
		{
			throw new ArgumentNullException("clientObjects");
		}
		ClientAction.CheckActionParameterInContext(this, clientObjects);
		if (clientObjects is ClientObjectCollection<T> clientObjects2)
		{
			return LoadQuery(clientObjects2);
		}
		if (clientObjects is ClientQueryable<T> clientQueryable)
		{
			return DataRetrieval.Retrieve(clientQueryable);
		}
		throw new NotSupportedException();
	}

	internal static bool CanHandleResponseSchema(Version responseSchemaVersion)
	{
		for (int i = 0; i < s_supportedSchemaVersions.Length; i++)
		{
			if (s_supportedSchemaVersions[i] == responseSchemaVersion)
			{
				return true;
			}
		}
		return false;
	}

	internal void AddStream(string streamId, ChunkStreamBuilder stream)
	{
		if (m_streamsFromServer == null)
		{
			m_streamsFromServer = new Dictionary<string, ChunkStreamBuilder>();
		}
		if (m_streamsFromServer.TryGetValue(streamId, out var value))
		{
			value?.Close();
		}
		m_streamsFromServer[streamId] = stream;
	}

	internal Stream GetStreamAndRemoveFromContext(string streamId)
	{
		if (m_streamsFromServer == null)
		{
			throw new ArgumentOutOfRangeException("streamId");
		}
		ChunkStreamBuilder chunkStreamBuilder = m_streamsFromServer[streamId];
		m_streamsFromServer.Remove(streamId);
		return chunkStreamBuilder.CreateReadonlyStream();
	}

	public void Dispose()
	{
		Dispose(disposing: true);
		GC.SuppressFinalize(this);
	}

	protected virtual void Dispose(bool disposing)
	{
		if (!disposing || m_streamsFromServer == null)
		{
			return;
		}
		foreach (ChunkStreamBuilder value in m_streamsFromServer.Values)
		{
			value.Close();
		}
		m_streamsFromServer = null;
	}

	internal void SetTraceCorrelationId(string value)
	{
		m_traceCorrelationId = value;
	}
}
