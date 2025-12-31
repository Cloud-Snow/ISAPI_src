using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Net.Http;
using System.Web;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess;

internal interface IDelveApiContext
{
	HttpContext RequestContext { get; }

	Uri ApiRootUrl { get; }

	NameValueCollection RequestHttpHeaders { get; }

	bool IsOriginalRequestThread { get; }

	Uri SharePointServerUrl { get; }

	Uri ExchangeServerUrl { get; }

	Uri AzureActiveDirectoryServerUrl { get; }

	Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.FlightConfiguration FlightConfiguration { get; }

	string UserDisplayName { get; }

	string UserName { get; }

	string ClientType { get; }

	string ClientTypeScenario { get; set; }

	string ClientVersion { get; }

	string LatestKnownClientVersion { get; }

	Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ClientPlatform ClientPlatform { get; }

	string RawClientType { get; }

	bool EdogFwdOverride { get; }

	bool LegacyExoPreviewAddressOverride { get; }

	bool ExoProfileImagesOverride { get; }

	bool NoQueryThreadsOverride { get; }

	HashSet<string> RequestOverrideFlags { get; }

	string DiscoveryServiceAccessToken { get; }

	string EwsAccessToken { get; }

	string AzureActiveDirectoryAccessToken { get; }

	void ValidateHeader(HttpRequestMessage request, bool throwIfPlatformHeaderMissing);
}
