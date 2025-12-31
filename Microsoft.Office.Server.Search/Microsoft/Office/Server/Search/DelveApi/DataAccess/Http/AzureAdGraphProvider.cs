using System;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Runtime.Serialization.Json;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities;
using Microsoft.Office.Server.Search.DelveApi.REST;
using Microsoft.Office.Server.Utilities;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;

internal sealed class AzureAdGraphProvider
{
	private const string GetUserProfileByAnyEmailQueryTemplate = "users?$filter=proxyAddresses/any(e:%20e%20eq%20'smtp:{0}')&api-version={1}";

	private const string GetUserProfileByAadObjectIdQueryTemplate = "users/{0}?api-version={1}";

	private const string GetAllUserGroupsTemplate = "users/{0}/memberOf?api-version=1.4-previewInternal";

	private const string GetGroupInfoByIdTemplate = "groups/{0}?$expand=members&api-version=1.4-previewInternal";

	private const string AddUserToGroupQueryTemplate = "groups/{0}/$links/members?api-version={1}";

	private const string AddUserToGroupContentTemplate = "{{\"url\":\"{0}\"}}";

	private const string RemoveUserFromGroupQueryTemplate = "groups/{0}/$links/members/{1}?api-version={2}";

	private const string GetUserIsMemberOfGroupQueryTemplate = "isMemberOf?api-version={0}";

	private const string GetUserIsMemberOfGroupContentTemplate = "{{\"groupId\":\"{0}\",\"memberId\":\"{1}\"}}";

	private const string GetUserIsOwnerOfGroupQueryTemplate = "groups/{0}/owners?$filter=objectId eq '{1}'&api-version={2}";

	private const string LatestApiProdVersion = "1.5";

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient aadGraphHttpClient;

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext;

	public AzureAdGraphProvider(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext, Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient aadGraphHttpClient)
	{
		this.apiContext = apiContext;
		this.aadGraphHttpClient = aadGraphHttpClient;
	}

	public Task<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphUser> GetUserProfileByAnyEmailAsync(string email)
	{
		string graphQuery = string.Format(CultureInfo.InvariantCulture, "users?$filter=proxyAddresses/any(e:%20e%20eq%20'smtp:{0}')&api-version={1}", new object[2]
		{
			WebUtility.UrlEncode(email),
			"1.5"
		});
		return ExecuteQueryForAadUser(graphQuery, string.Format(CultureInfo.InvariantCulture, "Email '{0}' not found", new object[1] { email }));
	}

	public Task<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphUser> GetUserProfileByAadObjectIdAsync(Guid aadObjectId)
	{
		string graphQuery = string.Format(CultureInfo.InvariantCulture, "users/{0}?api-version={1}", new object[2] { aadObjectId, "1.5" });
		return ExecuteQueryForAadUser(graphQuery, string.Format(CultureInfo.InvariantCulture, "AadObjectId '{0}' not found", new object[1] { aadObjectId }));
	}

	public async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphGroup> GetGroupInfoByIdAsync(Guid groupId)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-AAD-GetGroupInfoById", TaggingUtilities.ReserveTag(8754575u), TaggingUtilities.ReserveTag(8754576u), TaggingUtilities.ReserveTag(8754577u));
		string graphQuery = string.Format(CultureInfo.InvariantCulture, "groups/{0}?$expand=members&api-version=1.4-previewInternal", new object[1] { groupId });
		try
		{
			Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AadGraphResponse<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphGroup> queryResult = await ExecuteQueryAsync<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphGroup>(HttpMethod.Get, graphQuery).ConfigureAwait(continueOnCapturedContext: false);
			queryResult.ValidateResponseAndThrow(graphQuery);
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphGroup group = queryResult.Content;
			if (group == null)
			{
				ULS.SendTraceTag(8754578u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Group not found. Query: {0}", graphQuery);
				string message = $"Group not found by groupId: {groupId}";
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierNotFoundException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.GroupNotFound, message);
			}
			monitor.Success();
			return group;
		}
		catch (Exception ex)
		{
			monitor.DelveApiFailure(ex, TaggingUtilities.ReserveTag(8754579u), TaggingUtilities.ReserveTag(8754580u));
			if (ex is Microsoft.Office.Server.Search.DelveApi.MiddleTierException)
			{
				throw;
			}
			ULS.SendTraceTag(8754581u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Failed to execute AAD query '{0}'. Exception: {1}", graphQuery, ex);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.AadQueryFailed, "Failed to execute AAD query: {0}", ex.Message);
		}
	}

	public async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphGroup[]> GetAllUserGroups(Guid userId)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-AAD-GetAllUserGroups", TaggingUtilities.ReserveTag(8938058u), TaggingUtilities.ReserveTag(8938059u), TaggingUtilities.ReserveTag(8938060u));
		string graphQuery = string.Format(CultureInfo.InvariantCulture, "users/{0}/memberOf?api-version=1.4-previewInternal", new object[1] { userId });
		try
		{
			Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AadGraphResponse<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonValueArrayWrapper<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphGroup>> queryResult = await ExecuteQueryAsync<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonValueArrayWrapper<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphGroup>>(HttpMethod.Get, graphQuery).ConfigureAwait(continueOnCapturedContext: false);
			queryResult.ValidateResponseAndThrow(graphQuery);
			monitor.Success();
			return queryResult.Content.Array;
		}
		catch (Exception ex)
		{
			monitor.DelveApiFailure(ex, TaggingUtilities.ReserveTag(8938061u), TaggingUtilities.ReserveTag(8938062u));
			if (ex is Microsoft.Office.Server.Search.DelveApi.MiddleTierException)
			{
				throw;
			}
			ULS.SendTraceTag(8938063u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Failed to execute AAD query '{0}'. Exception: {1}", graphQuery, ex);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.AadQueryFailed, "Failed to execute AAD query: {0}", ex.Message);
		}
	}

	public async Task<bool> IsUserGroupMember(Guid groupId, Guid userId)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-AAD-IsUserGroupMember", TaggingUtilities.ReserveTag(8938064u), TaggingUtilities.ReserveTag(8938065u), TaggingUtilities.ReserveTag(8938066u));
		string graphQuery = string.Format(CultureInfo.InvariantCulture, "isMemberOf?api-version={0}", new object[1] { "1.5" });
		string graphQueryContent = string.Format(CultureInfo.InvariantCulture, "{{\"groupId\":\"{0}\",\"memberId\":\"{1}\"}}", new object[2] { groupId, userId });
		try
		{
			Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AadGraphResponse<object> result = await ExecuteQueryAsync<object>(HttpMethod.Post, graphQuery, graphQueryContent).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			result.ValidateResponseAndThrow(graphQuery);
			return result.Content.ToString().Contains("true");
		}
		catch (Exception ex)
		{
			monitor.DelveApiFailure(ex, TaggingUtilities.ReserveTag(8938067u), TaggingUtilities.ReserveTag(8938068u));
			if (ex is Microsoft.Office.Server.Search.DelveApi.MiddleTierException)
			{
				throw;
			}
			ULS.SendTraceTag(8938069u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Failed to execute AAD query '{0}'. Exception: {1}", graphQuery, ex);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.AadQueryFailed, "Failed to execute AAD query: {0}", ex.Message);
		}
	}

	public async Task<bool> IsUserGroupOwner(Guid groupId, Guid userId)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-AAD-IsUserGroupOwner", TaggingUtilities.ReserveTag(8938070u), TaggingUtilities.ReserveTag(8938071u), TaggingUtilities.ReserveTag(8938072u));
		string graphQuery = string.Format(CultureInfo.InvariantCulture, "groups/{0}/owners?$filter=objectId eq '{1}'&api-version={2}", new object[3] { groupId, userId, "1.5" });
		try
		{
			Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AadGraphResponse<object> result = await ExecuteQueryAsync<object>(HttpMethod.Get, graphQuery).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return result.StatusCode == HttpStatusCode.OK;
		}
		catch (Exception ex)
		{
			monitor.DelveApiFailure(ex, TaggingUtilities.ReserveTag(8938073u), TaggingUtilities.ReserveTag(8938074u));
			if (ex is Microsoft.Office.Server.Search.DelveApi.MiddleTierException)
			{
				throw;
			}
			ULS.SendTraceTag(8938075u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Failed to execute AAD query '{0}'. Exception: {1}", graphQuery, ex);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.AadQueryFailed, "Failed to execute AAD query: {0}", ex.Message);
		}
	}

	public async Task<bool> AddUserToGroup(Guid groupId, Guid userId)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-AAD-AddUserToGroup", TaggingUtilities.ReserveTag(8938076u), TaggingUtilities.ReserveTag(8938077u), TaggingUtilities.ReserveTag(8938078u));
		string graphQuery = string.Format(CultureInfo.InvariantCulture, "groups/{0}/$links/members?api-version={1}", new object[2] { groupId, "1.5" });
		Uri graphQueryGetUserUrl = new Uri(relativeUri: string.Format(CultureInfo.InvariantCulture, "users/{0}?api-version={1}", new object[2] { userId, "1.5" }), baseUri: apiContext.AzureActiveDirectoryServerUrl);
		string graphQueryContent = string.Format(CultureInfo.InvariantCulture, "{{\"url\":\"{0}\"}}", new object[1] { graphQueryGetUserUrl });
		try
		{
			Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AadGraphResponse<object> result = await ExecuteQueryAsync<object>(HttpMethod.Post, graphQuery, graphQueryContent).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return result.StatusCode == HttpStatusCode.NoContent;
		}
		catch (Exception ex)
		{
			monitor.DelveApiFailure(ex, TaggingUtilities.ReserveTag(8938079u), TaggingUtilities.ReserveTag(8938080u));
			if (ex is Microsoft.Office.Server.Search.DelveApi.MiddleTierException)
			{
				throw;
			}
			ULS.SendTraceTag(8938081u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Failed to execute AAD query '{0}'. Exception: {1}", graphQuery, ex);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.AadQueryFailed, "Failed to execute AAD query: {0}", ex.Message);
		}
	}

	public async Task<bool> RemoveUserFromGroup(Guid groupId, Guid userId)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-AAD-RemoveUserFromGroup", TaggingUtilities.ReserveTag(8938082u), TaggingUtilities.ReserveTag(8938083u), TaggingUtilities.ReserveTag(8938112u));
		string graphQuery = string.Format(CultureInfo.InvariantCulture, "groups/{0}/$links/members/{1}?api-version={2}", new object[3] { groupId, userId, "1.5" });
		try
		{
			Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AadGraphResponse<object> result = await ExecuteQueryAsync<object>(HttpMethod.Delete, graphQuery).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return result.StatusCode == HttpStatusCode.NoContent;
		}
		catch (Exception ex)
		{
			monitor.DelveApiFailure(ex, TaggingUtilities.ReserveTag(8938113u), TaggingUtilities.ReserveTag(8938114u));
			if (ex is Microsoft.Office.Server.Search.DelveApi.MiddleTierException)
			{
				throw;
			}
			ULS.SendTraceTag(8938115u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Failed to execute AAD query '{0}'. Exception: {1}", graphQuery, ex);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.AadQueryFailed, "Failed to execute AAD query: {0}", ex.Message);
		}
	}

	private async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphUser> ExecuteQueryForAadUser(string graphQuery, string userNotFoundMessage)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-AAD-ExecuteQueryForAadUser", TaggingUtilities.ReserveTag(8714386u), TaggingUtilities.ReserveTag(8714387u), TaggingUtilities.ReserveTag(8714388u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AadGraphResponse<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonValueArrayWrapper<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphUser>> response = await ExecuteQueryAsync<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonValueArrayWrapper<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphUser>>(HttpMethod.Get, graphQuery).ConfigureAwait(continueOnCapturedContext: false);
			response.ValidateResponseAndThrow(graphQuery);
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonValueArrayWrapper<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphUser> users = response.Content;
			if (users == null)
			{
				monitor.ExpectedFailure(TaggingUtilities.ReserveTag(8714389u), userNotFoundMessage);
				return null;
			}
			monitor.Success();
			return users.Array.FirstOrDefault();
		}
		catch (Exception ex)
		{
			monitor.DelveApiFailure(ex, TaggingUtilities.ReserveTag(8714390u), TaggingUtilities.ReserveTag(8714391u));
			if (ex is Microsoft.Office.Server.Search.DelveApi.MiddleTierException)
			{
				throw;
			}
			ULS.SendTraceTag(8714392u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Failed to execute AAD query '{0}'. Exception: {1}", graphQuery, ex);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.AadQueryFailed, "Failed to execute AAD query: {0}", ex.Message);
		}
	}

	private async Task<Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AadGraphResponse<T>> ExecuteQueryAsync<T>(HttpMethod httpMethod, string graphQuery, string graphQueryContent = null)
	{
		Stopwatch stopwatch = Stopwatch.StartNew();
		Uri graphQueryUrl = new Uri(apiContext.AzureActiveDirectoryServerUrl, graphQuery);
		Guid originalCorrelationId = ULS.CorrelationGet();
		try
		{
			return await ExecuteQueryAsyncCore<T>(httpMethod, graphQueryUrl, graphQueryContent).ConfigureAwait(continueOnCapturedContext: false);
		}
		finally
		{
			ULS.CorrelationCloseExistingAndStartNew(originalCorrelationId);
			string output = string.Format(CultureInfo.InvariantCulture, "AAD graph query '{0}' executed in {1}ms", new object[2] { graphQuery, stopwatch.ElapsedMilliseconds });
			ULS.SendTraceTag(8714393u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, output);
		}
	}

	private async Task<Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AadGraphResponse<T>> ExecuteQueryAsyncCore<T>(HttpMethod httpMethod, Uri graphQueryUrl, string graphQueryContent = null)
	{
		Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.SharePointOmUtilities utilities = new Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.SharePointOmUtilities();
		HttpWebRequest request = Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AadGraphHttpClient.GetHttpWebRequest(authenticationRealm: utilities.AuthenticationRealm, requestMethod: httpMethod.ToString(), url: graphQueryUrl.AbsoluteUri, jsonBody: graphQueryContent);
		T queryResult;
		HttpStatusCode responseCode;
		try
		{
			HttpWebResponse httpWebResponse = (HttpWebResponse)(await ((Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AadGraphHttpClient)aadGraphHttpClient).SendAsyncReturnResponse(request, 1).ConfigureAwait(continueOnCapturedContext: false));
			using HttpWebResponse response = httpWebResponse;
			DataContractJsonSerializer dataContractJsonSerializer = new DataContractJsonSerializer(typeof(T));
			queryResult = (T)dataContractJsonSerializer.ReadObject(response.GetResponseStream());
			responseCode = response.StatusCode;
		}
		catch (Exception ex)
		{
			WebException ex2 = ex as WebException;
			if (ex2 == null && (ex2 = ex.InnerException as WebException) == null)
			{
				throw;
			}
			HttpWebResponse httpWebResponse2 = ex2.Response as HttpWebResponse;
			if (httpWebResponse2.StatusCode != HttpStatusCode.BadRequest && httpWebResponse2.StatusCode != HttpStatusCode.NotFound)
			{
				if (httpWebResponse2.StatusCode == HttpStatusCode.Unauthorized || httpWebResponse2.StatusCode == HttpStatusCode.Forbidden)
				{
					throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.AadAuthorizationError, "Failed to authorize with AAD.");
				}
				throw;
			}
			queryResult = default(T);
			responseCode = httpWebResponse2.StatusCode;
		}
		bool isSuccessStatusCode = responseCode < HttpStatusCode.MultipleChoices && responseCode >= HttpStatusCode.OK;
		return new Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AadGraphResponse<T>(queryResult, responseCode, isSuccessStatusCode);
	}

	private static Microsoft.Office.Server.Search.DelveApi.MiddleTierException CreateAadQueryException(HttpRequestMessage request, HttpResponseMessage response = null, string exceptionMessage = null)
	{
		string text = "Failed to execute AAD query.";
		if (!string.IsNullOrEmpty(exceptionMessage))
		{
			text = text + " Exception: " + exceptionMessage;
		}
		Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException ex = new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.AadQueryFailed, text);
		ex.InnerRequestMethod = request.Method;
		ex.InnerRequestUri = request.RequestUri;
		ex.InnerRequestStatusCode = response?.StatusCode;
		return ex;
	}
}
