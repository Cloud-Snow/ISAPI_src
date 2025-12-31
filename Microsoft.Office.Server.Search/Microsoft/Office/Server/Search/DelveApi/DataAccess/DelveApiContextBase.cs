using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web;
using System.Web.Http;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess;

internal abstract class DelveApiContextBase : Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext
{
	private static readonly Regex ClientVersionPattern = new Regex("^\\d+\\.\\d+\\.\\d+\\.\\d+", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);

	private readonly int originalRequestThreadId;

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.FlightConfiguration flightConfiguration;

	private string rawClientType;

	private Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ClientPlatform? clientPlatform;

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IServiceDiscoveryProvider serviceDiscovery;

	private IDictionary<string, Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.ServiceDiscoveryProvider.ServiceEndpoint> serviceEndpoints;

	private HashSet<string> requestOverrideFlags;

	private string clientVersion;

	public HttpContext RequestContext { get; private set; }

	public NameValueCollection RequestHttpHeaders => RequestContext.Request.Headers;

	public bool IsOriginalRequestThread => Thread.CurrentThread.ManagedThreadId == originalRequestThreadId;

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.FlightConfiguration FlightConfiguration => flightConfiguration ?? (flightConfiguration = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.FlightConfiguration(RequestContext));

	public string ClientType
	{
		get
		{
			if (ClientPlatform.IsWebClient())
			{
				return RawClientType;
			}
			if (!string.IsNullOrEmpty(ClientTypeScenario))
			{
				return RawClientType + ClientTypeScenario;
			}
			return RawClientType;
		}
	}

	public string ClientTypeScenario { get; set; }

	public string RawClientType => rawClientType ?? (rawClientType = RequestContext.CreateDelveClientTypeString());

	public HashSet<string> RequestOverrideFlags
	{
		get
		{
			if (requestOverrideFlags == null)
			{
				string text = RequestContext.Request.QueryString["overrides"];
				requestOverrideFlags = (string.IsNullOrEmpty(text) ? new HashSet<string>() : new HashSet<string>(text.ToLower().Split(',')));
			}
			return requestOverrideFlags;
		}
	}

	public string ClientVersion
	{
		get
		{
			if (string.IsNullOrEmpty(clientVersion))
			{
				clientVersion = RequestContext.GetDelveClientVersionString();
			}
			return clientVersion;
		}
	}

	public string LatestKnownClientVersion { get; private set; }

	public Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ClientPlatform ClientPlatform
	{
		get
		{
			if (!clientPlatform.HasValue)
			{
				clientPlatform = RequestContext.GetDelveClientPlatform();
			}
			return clientPlatform.Value;
		}
	}

	public bool EdogFwdOverride => RequestOverrideFlags.Contains("edogfwd");

	protected virtual bool NoDiscoveryOverride => RequestOverrideFlags.Contains("nodiscovery");

	public bool LegacyExoPreviewAddressOverride => RequestOverrideFlags.Contains("legacyexopreviews");

	public bool ExoProfileImagesOverride => RequestOverrideFlags.Contains("exoprofileimages");

	public bool NoQueryThreadsOverride => RequestOverrideFlags.Contains("noquerythreads");

	protected virtual Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IServiceDiscoveryProvider ServiceDiscovery => serviceDiscovery ?? (serviceDiscovery = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.ServiceDiscoveryProvider(this));

	public abstract Uri SharePointServerUrl { get; protected set; }

	public abstract Uri ExchangeServerUrl { get; }

	public virtual Uri AzureActiveDirectoryServerUrl
	{
		get
		{
			throw new NotImplementedException();
		}
	}

	public abstract string UserDisplayName { get; }

	public abstract string UserName { get; }

	public abstract Uri ApiRootUrl { get; }

	public string DiscoveryServiceAccessToken => RequestHttpHeaders.Get("X-Delve-DiscoveryToken") ?? string.Empty;

	public string EwsAccessToken => RequestHttpHeaders.Get("X-Delve-EwsToken") ?? string.Empty;

	public string AzureActiveDirectoryAccessToken => RequestHttpHeaders.Get("X-Delve-AadToken") ?? string.Empty;

	protected DelveApiContextBase(HttpContext httpContext)
	{
		RequestContext = httpContext;
		originalRequestThreadId = Thread.CurrentThread.ManagedThreadId;
	}

	protected Uri GetExchangeMailHostUrl()
	{
		return GetServiceEndpoint("Mail@O365_EXCHANGE").ServiceResourceId;
	}

	protected Uri GetSharePointRootUrlAsync()
	{
		return GetServiceEndpoint("RootSite@O365_SHAREPOINT").ServiceResourceId;
	}

	protected Uri GetSharePointMySiteUrl()
	{
		return GetServiceEndpoint("MyFiles@O365_SHAREPOINT").ServiceResourceId;
	}

	protected Uri GetAzureActiveDirectoryUrl()
	{
		return GetServiceEndpoint("Directory@AZURE").ServiceEndpointUri;
	}

	public void ValidateHeader(HttpRequestMessage request, bool throwIfPlatformHeaderMissing)
	{
		try
		{
			clientVersion = RequestContext.GetDelveClientVersionString();
			this.clientPlatform = RequestContext.GetDelveClientPlatform(throwIfPlatformHeaderMissing);
			if (!string.IsNullOrEmpty(clientVersion))
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ClientPlatform? clientPlatform = this.clientPlatform;
				if (clientPlatform.GetValueOrDefault() != Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ClientPlatform.Unknown || !clientPlatform.HasValue)
				{
					CheckClientVersion(request, throwIfPlatformHeaderMissing);
				}
			}
		}
		catch (Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException ex)
		{
			if (ex.ErrorCode == Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.IncorrectClientVersionFormat)
			{
				ULS.SendTraceTag(8754569u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Failed to parse client version header - {0}", clientVersion);
			}
			else if (ex.ErrorCode == Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.MissingRequiredRequestHeader)
			{
				ULS.SendTraceTag(8754570u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Missing client platform header");
			}
			HttpResponseMessage response = request.CreateExceptionResponseMessage(ex);
			throw new HttpResponseException(response);
		}
	}

	private void CheckClientVersion(HttpRequestMessage request, bool throwIfPlatformHeaderMissing)
	{
		Match match = ClientVersionPattern.Match(clientVersion);
		if (!match.Success)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.IncorrectClientVersionFormat, "Invalid client version format");
		}
		string[] source;
		if (clientPlatform == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ClientPlatform.iOS)
		{
			LatestKnownClientVersion = "16.0.2014.1208";
			source = Microsoft.Office.Server.Search.DelveApi.DelveConstants.BlockedIosClientVersions;
		}
		else
		{
			if (clientPlatform != Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ClientPlatform.Android)
			{
				if (throwIfPlatformHeaderMissing)
				{
					throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.UnknownClientPlatform, string.Format(CultureInfo.InvariantCulture, "Unknown client platform: {0}", new object[1] { clientPlatform }));
				}
				return;
			}
			LatestKnownClientVersion = "16.0.2014.1208";
			source = Microsoft.Office.Server.Search.DelveApi.DelveConstants.BlockedAndroidClientVersions;
		}
		if (source.Contains(match.Value))
		{
			HttpResponseMessage httpResponseMessage = request.CreateExceptionResponseMessage(HttpStatusCode.NotAcceptable, "Unsupported client version", Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.UnsupportedVersionRequested);
			httpResponseMessage.Headers.Add("X-Delve-LatestClientVersion", LatestKnownClientVersion.ToString(CultureInfo.InvariantCulture));
			ULS.SendTraceTag(8754571u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Client is running an unsupported version - {0} : {1}.", clientPlatform, clientVersion);
			throw new HttpResponseException(httpResponseMessage);
		}
	}

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.ServiceDiscoveryProvider.ServiceEndpoint GetServiceEndpoint(string serviceEnityKey)
	{
		if (serviceEndpoints == null)
		{
			try
			{
				serviceEndpoints = ServiceDiscovery.GetServiceEndpoints().Result;
			}
			catch (AggregateException ex)
			{
				throw ex.InnerException;
			}
		}
		if (!serviceEndpoints.TryGetValue(serviceEnityKey, out var value))
		{
			return null;
		}
		return value;
	}
}
