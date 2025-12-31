using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Xml;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.ResourceStorage.WebServerSpecifics;

namespace Microsoft.SharePoint.Search.Extended.Administration.ResourceStorage;

internal class HttpClient : IResourceStoreOperations
{
	public enum ProtocolAbbriviations
	{
		http,
		https
	}

	private class ListXmlAttributes
	{
		public const string RESOURCE = "resource";

		public const string NAME = "name";

		public const string TYPE = "type";

		public const string MODIFIEDTIME = "modifiedtime";
	}

	private const string POST = "POST";

	private const string GET = "GET";

	private const string ARG_OPERATION = "OP";

	private const string ARG_URI = "URI";

	private const string OP_UPLOAD = "upload";

	private const string OP_DELETE = "delete";

	private const string OP_LIST = "list";

	private const string OP_EXISTS = "exists";

	private const string OP_MODIFIED = "modified";

	private const string RESOURCE_LAST_MODIFIED = "X-Resource-Last-Modified";

	private readonly ICredentials _credentials;

	private readonly IWebServerSpecifics _webServerSpecifics;

	public ResourceStoreConnectionInfo ResourceStoreConnectionInfo { get; private set; }

	public ProtocolAbbriviations Protocol { get; private set; }

	public int BlockSize { get; set; }

	internal HttpClient(ResourceStoreConnectionInfo resourceStoreConnectionInfo, ICredentials credentials, ProtocolAbbriviations protocol)
		: this(resourceStoreConnectionInfo, credentials, protocol, new IIS7Specifics())
	{
	}

	internal HttpClient(ResourceStoreConnectionInfo resourceStoreConnectionInfo, ICredentials credentials, ProtocolAbbriviations protocol, IWebServerSpecifics webServerSpecificOperations)
	{
		BlockSize = 4096;
		ResourceStoreConnectionInfo = resourceStoreConnectionInfo;
		Protocol = protocol;
		_credentials = credentials;
		_webServerSpecifics = webServerSpecificOperations;
	}

	private string getCompleteURI(string relativePath)
	{
		return $"{Protocol}://{ResourceStoreConnectionInfo.Address}/{relativePath}";
	}

	private void handleAuthentication(HttpWebRequest webRequest)
	{
		webRequest.Credentials = _credentials;
	}

	private HttpWebRequest PostRequest(string op, string path)
	{
		return PostRequest(op, path, "", 0L);
	}

	private HttpWebRequest PostRequest(string op, string path, long contentLength)
	{
		return PostRequest(op, path, "", contentLength);
	}

	private HttpWebRequest PostRequest(string op, string path, string additionalParams, long contentLength)
	{
		HttpWebRequest request = (HttpWebRequest)WebRequest.Create(getCompleteURI(_webServerSpecifics.ListScript.OriginalString) + "?URI=" + path + "&OP=" + op + additionalParams);
		return ConfigureRequest(request, "POST", contentLength);
	}

	private HttpWebRequest Request(string path)
	{
		return Request("GET", path);
	}

	private HttpWebRequest Request(string method, string path)
	{
		HttpWebRequest request = (HttpWebRequest)WebRequest.Create(getCompleteURI(path));
		return ConfigureRequest(request, method, null);
	}

	private HttpWebRequest ConfigureRequest(HttpWebRequest request, string method, long? contentLength)
	{
		request.UserAgent = GetType().Assembly.FullName;
		handleAuthentication(request);
		request.Method = method;
		if (contentLength.HasValue)
		{
			request.ContentLength = contentLength.Value;
		}
		return request;
	}

	private void ValidatePath(string path)
	{
		HttpWebRequest httpWebRequest = null;
		if (!path.EndsWith("/"))
		{
			httpWebRequest = (HttpWebRequest)WebRequest.Create(getCompleteURI(path + "/"));
			handleAuthentication(httpWebRequest);
			httpWebRequest.Method = "GET";
			WebResponse webResponse = null;
			try
			{
				webResponse = (HttpWebResponse)httpWebRequest.GetResponse();
			}
			catch
			{
			}
			if (webResponse != null)
			{
				throw new AdminException(ErrorCodeRes.ResourceDownloadError, path);
			}
		}
	}

	private bool Exists(string path, bool folder)
	{
		try
		{
			if (!folder)
			{
				PostRequest("exists", path).GetResponse();
			}
			else
			{
				PostRequest("exists", path, "&RSTF=true", 0L).GetResponse();
			}
			return true;
		}
		catch (WebException ex)
		{
			using (HttpWebResponse httpWebResponse = (HttpWebResponse)ex.Response)
			{
				if (httpWebResponse != null && httpWebResponse.StatusCode == HttpStatusCode.NotFound)
				{
					return false;
				}
			}
			return HandleException(ex);
		}
		catch (Exception ex2)
		{
			return HandleException(ex2);
		}
	}

	private bool HandleException(Exception ex)
	{
		if (ex is WebException && ((WebException)ex).Status == WebExceptionStatus.ConnectFailure)
		{
			throw new AdminException(ErrorCodeRes.ResourceConnectionError, ex);
		}
		throw ex;
	}

	public void Upload(string path, Stream resource)
	{
		FileInfo fileInfo = new FileInfo(path);
		string path2 = path.TrimEnd(fileInfo.FullName.ToCharArray());
		if (!Exists(path2, folder: true))
		{
			throw new AdminException(ErrorCodeRes.ResourceInvalidFolderPathError, path);
		}
		HttpWebRequest httpWebRequest = PostRequest("upload", path, resource.Length);
		httpWebRequest.AllowWriteStreamBuffering = true;
		httpWebRequest.Timeout = int.MaxValue;
		httpWebRequest.KeepAlive = false;
		try
		{
			using (Stream stream = httpWebRequest.GetRequestStream())
			{
				byte[] array = new byte[BlockSize];
				int num = 0;
				while ((num = resource.Read(array, 0, array.Length)) != 0)
				{
					stream.Write(array, 0, num);
					stream.Flush();
				}
			}
			httpWebRequest.GetResponse();
		}
		catch (Exception ex)
		{
			HandleException(ex);
		}
	}

	public Stream Download(string path)
	{
		ValidatePath(path);
		Stream result = null;
		try
		{
			result = Request(path).GetResponse().GetResponseStream();
		}
		catch (Exception ex)
		{
			HandleException(ex);
		}
		return result;
	}

	public void Delete(string path)
	{
		try
		{
			PostRequest("delete", path).GetResponse();
		}
		catch (Exception ex)
		{
			HandleException(ex);
		}
	}

	public DateTime GetTimeStamp(string path)
	{
		string text = null;
		try
		{
			using HttpWebResponse httpWebResponse = (HttpWebResponse)PostRequest("modified", path).GetResponse();
			text = httpWebResponse.Headers["X-Resource-Last-Modified"];
		}
		catch (Exception ex)
		{
			HandleException(ex);
		}
		if (text == null)
		{
			throw new AdminException(ErrorCodeRes.LastModifiedNotIncludedInResponseError, path);
		}
		return DateTime.FromFileTimeUtc(long.Parse(text));
	}

	public bool Exists(string path)
	{
		return Exists(path, folder: false);
	}

	public IList<ResourceInfo> ListResources(string path)
	{
		IList<ResourceInfo> list = new List<ResourceInfo>();
		if (!path.StartsWith("/"))
		{
			path = "/" + path;
		}
		try
		{
			HttpWebRequest httpWebRequest = PostRequest("list", path);
			XmlTextReader xmlTextReader = new XmlTextReader(httpWebRequest.GetResponse().GetResponseStream());
			string text = string.Empty;
			string type = string.Empty;
			DateTime time = default(DateTime);
			while (xmlTextReader.Read())
			{
				if (!xmlTextReader.Name.Equals("resource", StringComparison.InvariantCultureIgnoreCase))
				{
					continue;
				}
				while (xmlTextReader.MoveToNextAttribute())
				{
					switch (xmlTextReader.Name)
					{
					case "name":
						if (!string.IsNullOrEmpty(xmlTextReader.Value))
						{
							text = xmlTextReader.Value;
							break;
						}
						throw new AdminException(ErrorCodeRes.ResourceNameNotIncludedInResponseError, path);
					case "type":
						if (!string.IsNullOrEmpty(xmlTextReader.Value))
						{
							type = xmlTextReader.Value;
							break;
						}
						throw new AdminException(ErrorCodeRes.ResourceTypeNotIncludedInResponseError, path);
					case "modifiedtime":
						if (xmlTextReader.Value != null)
						{
							time = DateTime.FromFileTimeUtc(long.Parse(xmlTextReader.Value));
							break;
						}
						throw new AdminException(ErrorCodeRes.LastModifiedNotIncludedInResponseError, path);
					}
				}
				list.Add(new ResourceInfoImpl(text, type, time, path.EndsWith("/") ? $"{path}{text}" : $"{path}/{text}"));
			}
		}
		catch (Exception ex)
		{
			HandleException(ex);
		}
		return list;
	}
}
