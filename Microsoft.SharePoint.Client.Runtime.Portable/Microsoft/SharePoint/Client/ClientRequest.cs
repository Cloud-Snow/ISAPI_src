using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Net;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Xml;
using Microsoft.SharePoint.Client.Mime;

namespace Microsoft.SharePoint.Client;

public class ClientRequest
{
	private class ExecuteQueryMimeInfo
	{
		private string m_boundary;

		private string m_mainPartCid;

		public string Boundary => m_boundary;

		public string MainPartCid => m_mainPartCid;

		public string ContentType => string.Format(CultureInfo.InvariantCulture, "multipart/related;type=\"application/xop+xml\";boundary=\"{0}\";start=\"{1}\";start-info=\"application/xml\"", new object[2] { Boundary, MainPartCid });

		public ExecuteQueryMimeInfo()
		{
			m_boundary = MimeUtility.CreateBoundary();
			m_mainPartCid = "<http://sharepoint.microsoft.com/client/" + DateTime.UtcNow.Ticks.ToString(CultureInfo.InvariantCulture) + ">";
		}
	}

	internal const long InvalidId = -1L;

	internal const int GenericErrorCode = -1;

	private const string MultiPartContentTypeFormat = "multipart/related;type=\"application/xop+xml\";boundary=\"{0}\";start=\"{1}\";start-info=\"application/xml\"";

	private const string MultiPartMainPartContentType = "application/xop+xml;charset=utf-8;type=\"application/xml\"";

	private static long s_sequenceId;

	private ClientRuntimeContext m_context;

	private HttpWebRequest m_request;

	private string m_soapPageUrl;

	private ClientRequestStatus m_requestStatus;

	private List<ClientAction> m_queries = new List<ClientAction>();

	private ClientAction m_lastAction;

	private List<ClientObject> m_clientObjectCleanupList;

	private List<ObjectPath> m_clientObjectPathCleanupList;

	private Stack<ExecutionScope> m_executionScopes;

	private SerializationContext m_serializationContext;

	private Dictionary<string, object> m_queryIdToObjectMap = new Dictionary<string, object>();

	public static long NextSequenceId => Interlocked.Increment(ref s_sequenceId);

	internal ClientRuntimeContext Context => m_context;

	public HttpWebRequest WebRequest
	{
		get
		{
			if (m_request == null)
			{
				m_request = Context.GetWebRequest(new Uri(SoapPageUrl));
				m_request.Method = "POST";
				m_request.ContentType = "text/xml";
			}
			return m_request;
		}
	}

	private string SoapPageUrl
	{
		get
		{
			if (string.IsNullOrEmpty(m_soapPageUrl))
			{
				m_soapPageUrl = m_context.Url;
				if (!m_soapPageUrl.EndsWith("/"))
				{
					m_soapPageUrl += "/";
				}
				m_soapPageUrl += Context.ServiceRelativeUrl;
			}
			return m_soapPageUrl;
		}
	}

	internal ClientRequestStatus RequestStatus => m_requestStatus;

	internal List<ClientAction> Actions => m_queries;

	internal ClientAction LastAction => m_lastAction;

	internal Stack<ExecutionScope> ExecutionScopes
	{
		get
		{
			if (m_executionScopes == null)
			{
				m_executionScopes = new Stack<ExecutionScope>();
			}
			return m_executionScopes;
		}
	}

	internal SerializationContext SerializationContext
	{
		get
		{
			if (m_serializationContext == null)
			{
				m_serializationContext = new SerializationContext(Context);
			}
			return m_serializationContext;
		}
	}

	internal Dictionary<string, object> QueryIdToObjectMap => m_queryIdToObjectMap;

	internal ClientRequest(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		m_context = context;
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	internal void AddQuery(ClientAction query)
	{
		if (m_requestStatus != ClientRequestStatus.Active)
		{
			throw new InvalidOperationException(Resources.GetString("RequestHasBeenExecuted"));
		}
		m_queries.Add(query);
		m_lastAction = query;
	}

	internal void AddObjectToQueryCleanupList(ClientObject obj)
	{
		if (m_clientObjectCleanupList == null)
		{
			m_clientObjectCleanupList = new List<ClientObject>();
		}
		m_clientObjectCleanupList.Add(obj);
	}

	internal void AddToObjectPathCleanupList(ObjectPath path)
	{
		if (m_clientObjectPathCleanupList == null)
		{
			m_clientObjectPathCleanupList = new List<ObjectPath>();
		}
		m_clientObjectPathCleanupList.Add(path);
	}

	private void CleanupQuery()
	{
		if (m_clientObjectCleanupList != null)
		{
			foreach (ClientObject clientObjectCleanup in m_clientObjectCleanupList)
			{
				clientObjectCleanup.CleanupQuery();
			}
			m_clientObjectCleanupList = null;
		}
		if (m_clientObjectPathCleanupList == null)
		{
			return;
		}
		foreach (ObjectPath clientObjectPathCleanup in m_clientObjectPathCleanupList)
		{
			clientObjectPathCleanup.Invalidate();
		}
		m_clientObjectPathCleanupList = null;
	}

	internal async Task ExecuteQuery()
	{
		if (m_requestStatus != ClientRequestStatus.Active)
		{
			throw new ClientRequestException(Resources.GetString("RequestHasBeenExecuted"));
		}
		m_requestStatus = ClientRequestStatus.InProgress;
		ChunkStringBuilder sb = BuildQuery();
		CleanupQuery();
		await ExecuteQueryToServer(sb).ConfigureAwait(continueOnCapturedContext: false);
	}

	private ChunkStringBuilder BuildQuery()
	{
		SerializationContext serializationContext = SerializationContext;
		ChunkStringBuilder chunkStringBuilder = new ChunkStringBuilder();
		XmlWriterSettings xmlWriterSettings = new XmlWriterSettings();
		xmlWriterSettings.OmitXmlDeclaration = true;
		xmlWriterSettings.NewLineHandling = NewLineHandling.Entitize;
		XmlWriter xmlWriter = XmlWriter.Create(chunkStringBuilder.CreateTextWriter(CultureInfo.InvariantCulture), xmlWriterSettings);
		xmlWriter.WriteStartElement("Request", "http://schemas.microsoft.com/sharepoint/clientquery/2009");
		xmlWriter.WriteAttributeString("AddExpandoFieldTypeSuffix", "true");
		xmlWriter.WriteAttributeString("SchemaVersion", Context.RequestSchemaVersion.ToString());
		xmlWriter.WriteAttributeString("LibraryVersion", "16.0.0.0");
		if (!string.IsNullOrEmpty(m_context.ApplicationName))
		{
			xmlWriter.WriteAttributeString("ApplicationName", m_context.ApplicationName);
		}
		xmlWriter.WriteStartElement("Actions");
		Stack<ExecutionScope> stack = new Stack<ExecutionScope>();
		foreach (ClientAction query in m_queries)
		{
			if (query is ClientActionExecutionScopeStart)
			{
				ClientActionExecutionScopeStart clientActionExecutionScopeStart = (ClientActionExecutionScopeStart)query;
				clientActionExecutionScopeStart.Scope.WriteStart(xmlWriter, serializationContext);
				stack.Push(clientActionExecutionScopeStart.Scope);
			}
			else if (query is ClientActionExecutionScopeEnd)
			{
				ClientActionExecutionScopeEnd clientActionExecutionScopeEnd = (ClientActionExecutionScopeEnd)query;
				if (stack.Count == 0 || stack.Pop() != clientActionExecutionScopeEnd.Scope)
				{
					throw ExceptionHandlingScope.CreateInvalidUsageException();
				}
				clientActionExecutionScopeEnd.Scope.WriteEnd(xmlWriter, serializationContext);
			}
			else
			{
				query.WriteToXml(xmlWriter, serializationContext);
			}
		}
		if (stack.Count > 0)
		{
			throw ExceptionHandlingScope.CreateInvalidUsageException();
		}
		xmlWriter.WriteEndElement();
		xmlWriter.WriteStartElement("ObjectPaths");
		Dictionary<long, ObjectPath> dictionary = new Dictionary<long, ObjectPath>();
		while (true)
		{
			List<long> list = new List<long>();
			foreach (long key in serializationContext.Paths.Keys)
			{
				if (!dictionary.ContainsKey(key))
				{
					list.Add(key);
				}
			}
			if (list.Count == 0)
			{
				break;
			}
			for (int i = 0; i < list.Count; i++)
			{
				ObjectPath objectPath = m_context.ObjectPaths[list[i]];
				objectPath.WriteToXml(xmlWriter, serializationContext);
				dictionary[list[i]] = objectPath;
			}
		}
		xmlWriter.WriteEndElement();
		xmlWriter.WriteEndElement();
		xmlWriter.Flush();
		return chunkStringBuilder;
	}

	private bool IsMultiPartMime(string contentType, out string boundary)
	{
		boundary = MimeUtility.GetBoundary(contentType);
		if (!string.IsNullOrEmpty(contentType) && contentType.StartsWith("multipart/related") && !string.IsNullOrEmpty(boundary))
		{
			return true;
		}
		return false;
	}

	private void ProcessResponse(HttpWebResponse response)
	{
		string contentType = response.ContentType;
		HttpStatusCode statusCode = response.StatusCode;
		string boundary;
		bool flag = IsMultiPartMime(contentType, out boundary);
		if (statusCode != HttpStatusCode.OK || (!contentType.StartsWith("application/json") && !flag))
		{
			m_requestStatus = ClientRequestStatus.CompletedException;
			throw new ClientRequestException(Resources.GetString("RequestUnexpectedResponseWithContentTypeAndStatus", contentType, statusCode));
		}
		m_context.ProcessingResponse = true;
		try
		{
			using Stream stream = response.GetResponseStream();
			MimeReader mimeReader = null;
			Stream responseStream = stream;
			if (flag)
			{
				mimeReader = new MimeReader(stream, boundary);
				if (!mimeReader.ReadNextPart())
				{
					throw new ClientRequestException(Resources.GetString("RequestUnexpectedResponseWithContentTypeAndStatus", contentType, statusCode));
				}
				responseStream = mimeReader.GetContentStream();
			}
			ProcessResponseStream(responseStream);
			if (flag)
			{
				while (mimeReader.ReadNextPart())
				{
					int num = 2000;
					int remaining = num;
					MimeHeaders mimeHeaders = mimeReader.ReadHeaders(num, ref remaining);
					if (mimeHeaders.ContentID != null && !string.IsNullOrEmpty(mimeHeaders.ContentID.Value))
					{
						string text = mimeHeaders.ContentID.Value;
						if (text.StartsWith("<", StringComparison.Ordinal) && text.EndsWith(">", StringComparison.Ordinal))
						{
							text = text.Substring(1, text.Length - 2);
						}
						ChunkStreamBuilder chunkStreamBuilder = new ChunkStreamBuilder();
						chunkStreamBuilder.CopyFrom(mimeReader.GetContentStream());
						Context.AddStream(text, chunkStreamBuilder);
					}
				}
			}
			m_requestStatus = ClientRequestStatus.CompletedSuccess;
		}
		catch (Exception)
		{
			m_requestStatus = ClientRequestStatus.CompletedException;
			throw;
		}
		finally
		{
			m_context.ProcessingResponse = false;
		}
	}

	private void ProcessResponseStream(Stream responseStream)
	{
		StreamReader reader = new StreamReader(responseStream, Encoding.UTF8);
		JsonReader jsonReader = new JsonReader(reader, m_context);
		jsonReader.ReadArrayStart();
		if (!(jsonReader.ReadObject() is Dictionary<string, object> dictionary))
		{
			throw new ClientRequestException(Resources.GetString("RequestUnknownResponse"));
		}
		if (!dictionary.TryGetValue("SchemaVersion", out var value))
		{
			throw new ClientRequestException(Resources.GetString("RequestUnknownResponse"));
		}
		string text = value as string;
		if (string.IsNullOrEmpty(text))
		{
			throw new ClientRequestException(Resources.GetString("RequestUnknownResponse"));
		}
		m_context.ServerSchemaVersion = new Version(text);
		if (!dictionary.TryGetValue("LibraryVersion", out value))
		{
			throw new ClientRequestException(Resources.GetString("RequestUnknownResponse"));
		}
		string text2 = value as string;
		if (string.IsNullOrEmpty(text2))
		{
			throw new ClientRequestException(Resources.GetString("RequestUnknownResponse"));
		}
		m_context.ServerLibraryVersion = new Version(text2);
		if (dictionary.TryGetValue("TraceCorrelationId", out value))
		{
			m_context.SetTraceCorrelationId(value as string);
		}
		if (!dictionary.TryGetValue("ErrorInfo", out value))
		{
			throw new ClientRequestException(Resources.GetString("RequestUnknownResponse"));
		}
		object obj = value;
		if (obj != null)
		{
			if (!(obj is Dictionary<string, object> errorInfo))
			{
				throw new ClientRequestException(Resources.GetString("RequestUnknownResponse"));
			}
			ServerException ex = ServerException.CreateFromErrorInfo(errorInfo);
			throw ex;
		}
		if (!ClientRuntimeContext.CanHandleResponseSchema(m_context.ServerSchemaVersion))
		{
			throw new ClientRequestException(Resources.GetString("CannotHandleServerResponseSchema", text));
		}
		while (jsonReader.PeekTokenType() != JsonTokenType.ArrayEnd)
		{
			long num = jsonReader.ReadInt64();
			value = null;
			if (m_queryIdToObjectMap.TryGetValue(num.ToString(CultureInfo.InvariantCulture), out value) && value != null)
			{
				ClientObject clientObject = value as ClientObject;
				string objectType = null;
				if (clientObject != null && jsonReader.PeekTokenType() == JsonTokenType.ObjectStart && jsonReader.PeekObjectType(out objectType))
				{
					Type typeFromScriptType = ScriptTypeMap.GetTypeFromScriptType(objectType);
					if ((object)typeFromScriptType != null && (object)typeFromScriptType != clientObject.GetType() && ScriptTypeMap.CreateObjectFromScriptType(objectType, Context) is ClientObject clientObject2)
					{
						clientObject.SetTypedObject(clientObject2);
						value = clientObject2;
					}
				}
				if (value is IFromJson fromJson && !fromJson.CustomFromJson(jsonReader))
				{
					fromJson.FromJson(jsonReader);
				}
			}
			else
			{
				jsonReader.ReadObject();
			}
		}
	}

	private void WriteMimeStream(ExecuteQueryMimeInfo mimeInfo, ChunkStringBuilder sb, Stream requestStream)
	{
		MimeWriter mimeWriter = new MimeWriter(requestStream, mimeInfo.Boundary);
		mimeWriter.StartPart();
		mimeWriter.WriteHeader(MimeGlobals.ContentIDHeader, mimeInfo.MainPartCid);
		mimeWriter.WriteHeader(MimeGlobals.ContentTransferEncodingHeader, "8bit");
		mimeWriter.WriteHeader(MimeGlobals.ContentTypeHeader, "application/xop+xml;charset=utf-8;type=\"application/xml\"");
		mimeWriter.WriteHeader(MimeGlobals.ContentLengthHeader, sb.Length.ToString(CultureInfo.InvariantCulture));
		sb.WriteContentAsUTF8(mimeWriter.GetContentStream());
		foreach (StreamInfo stream in SerializationContext.Streams)
		{
			mimeWriter.StartPart();
			mimeWriter.WriteHeader(MimeGlobals.ContentIDHeader, "<" + stream.Id + ">");
			mimeWriter.WriteHeader(MimeGlobals.ContentTransferEncodingHeader, "binary");
			mimeWriter.WriteHeader(MimeGlobals.ContentTypeHeader, "application/octet-stream");
			mimeWriter.WriteHeader(MimeGlobals.ContentLengthHeader, stream.Stream.Length.ToString(CultureInfo.InvariantCulture));
			Stream contentStream = mimeWriter.GetContentStream();
			ChunkStreamBuilder.CopyStream(stream.Stream, contentStream);
			stream.Stream.Dispose();
		}
		mimeWriter.Close();
	}

	private async Task ExecuteQueryToServer(ChunkStringBuilder sb)
	{
		await m_context.OnExecutingWebRequestAsync(new WebRequestEventArgs(WebRequest)).ConfigureAwait(continueOnCapturedContext: false);
		WebRequest.ContentType = "text/xml";
		WebRequest.Method = "POST";
		ExecuteQueryMimeInfo mimeInfo = null;
		if (SerializationContext.Streams != null && SerializationContext.Streams.Count > 0)
		{
			mimeInfo = new ExecuteQueryMimeInfo();
			WebRequest.ContentType = mimeInfo.ContentType;
		}
		Stream requestStream = await ClientUtility.GetRequestStreamTask(WebRequest).ConfigureAwait(continueOnCapturedContext: false);
		if (mimeInfo != null)
		{
			WriteMimeStream(mimeInfo, sb, requestStream);
		}
		else
		{
			sb.WriteContentAsUTF8(requestStream);
		}
		requestStream.Flush();
		requestStream.Dispose();
		try
		{
			HttpWebResponse httpWebResponse = (await ClientUtility.GetResponseTask(WebRequest).ConfigureAwait(continueOnCapturedContext: false)) as HttpWebResponse;
			HttpWebResponse response = httpWebResponse;
			ProcessResponse(response);
		}
		catch (WebException webException)
		{
			m_context.OnWebRequestError(new WebRequestErrorEventArgs(WebRequest, webException));
			throw;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	internal void AddQueryIdAndResultObject(long id, object obj)
	{
		if (m_requestStatus != ClientRequestStatus.Active)
		{
			throw new InvalidOperationException(Resources.GetString("RequestHasBeenExecuted"));
		}
		m_queryIdToObjectMap[id.ToString(CultureInfo.InvariantCulture)] = obj;
		if (obj is ClientObject clientObject && clientObject.ObjectData.AssociatedObject != null)
		{
			m_queryIdToObjectMap[id.ToString(CultureInfo.InvariantCulture)] = clientObject.ObjectData.AssociatedObject;
		}
	}
}
