using System;
using System.Globalization;
using System.Net.Http;
using System.Threading.Tasks;
using System.Web.Http;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;
using Microsoft.Office.Server.Search.DelveApi.DataModel;
using Microsoft.Office.Server.Search.DelveApi.REST;
using Newtonsoft.Json;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST;

internal sealed class UserProfileApplicationRestApi : Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IUserProfileApplication
{
	private const string SharePointApiDelveSettingsFlag = "userprofile/delveflags/{0}";

	private const string SharePointApiSaveUserProfileSettings = "people/me/settings/delveflags";

	private const string SharePointApiOfficeGraphEnabledFlag = "people/me/settings/isgraphenabled";

	private const string SharePointApiPersonMru = "people/me/mru";

	public const string SharePointProfileData = "_api/SP.Publishing.PersonMagazine.GetPersonMagazineUserProfileDataForUser";

	public const string SharePointProfileDirectsData = "_api/SP.Publishing.PersonMagazine.GetPersonMagazineUserProfileDirectsDataForUser";

	public const string SharePointProfileAccountNameQuery = "?accountName='{0}'";

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient httpClient;

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext;

	private Uri sharePointDelveApiServerUrl;

	private Uri sharePointServerUrl;

	private Uri SharePointDelveApiServerUrl
	{
		get
		{
			if (sharePointDelveApiServerUrl == null)
			{
				sharePointDelveApiServerUrl = new Uri(apiContext.SharePointServerUrl, "_vti_bin/DelveApi.ashx");
			}
			return sharePointDelveApiServerUrl;
		}
	}

	private Uri SharePointServerUrl
	{
		get
		{
			if (sharePointServerUrl == null)
			{
				sharePointServerUrl = apiContext.SharePointServerUrl;
			}
			return sharePointServerUrl;
		}
	}

	public UserProfileApplicationRestApi(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext, Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient httpClient)
	{
		this.httpClient = httpClient;
		this.apiContext = apiContext;
	}

	public Task<bool> GetDelveSettingsFlag(int flag)
	{
		string query = string.Format(CultureInfo.InvariantCulture, "userprofile/delveflags/{0}", new object[1] { flag });
		Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.HttpRequestExecutor<bool> sharePointRequestExecutor = GetSharePointRequestExecutor<bool>("GetDelveSettingsFlag");
		return sharePointRequestExecutor.PerformGetRequestAsync(CreateRequestUri(query));
	}

	public Task<bool> SetDelveSettingsFlag(int flag, bool state)
	{
		string query = string.Format(CultureInfo.InvariantCulture, "userprofile/delveflags/{0}", new object[1] { flag });
		HttpContent content = new StringContent(state.ToString());
		Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.HttpRequestExecutor<bool> sharePointRequestExecutor = GetSharePointRequestExecutor<bool>("SetDelveSettingsFlag");
		return sharePointRequestExecutor.PerformPostRequestAsync(CreateRequestUri(query), content);
	}

	public Task<bool> SetDelveSettingsFlags(int flags)
	{
		HttpContent content = new StringContent(JsonConvert.SerializeObject(flags));
		Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.HttpRequestExecutor<bool> sharePointRequestExecutor = GetSharePointRequestExecutor<bool>("SetDelveSettingsFlags");
		return sharePointRequestExecutor.PerformPostRequestAsync(CreateRequestUri("people/me/settings/delveflags"), content);
	}

	public Task<int> SetOfficeGraphEnabled(bool enabled)
	{
		HttpContent content = new StringContent(JsonConvert.SerializeObject(enabled));
		Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.HttpRequestExecutor<int> sharePointRequestExecutor = GetSharePointRequestExecutor<int>("SetOfficeGraphEnabled");
		return sharePointRequestExecutor.PerformPostRequestAsync(CreateRequestUri("people/me/settings/isgraphenabled"), content);
	}

	public Task<bool> AddToPersonMru(string name, string email)
	{
		PersonMru personMru = new PersonMru();
		personMru.Name = name;
		personMru.Email = email;
		PersonMru value = personMru;
		HttpContent content = new StringContent(JsonConvert.SerializeObject(value));
		Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.HttpRequestExecutor<bool> sharePointRequestExecutor = GetSharePointRequestExecutor<bool>("AddToPersonMru");
		return sharePointRequestExecutor.PerformPostRequestAsync(CreateRequestUri("people/me/mru"), content);
	}

	public Task<bool> GetOfficeGraphEnabled()
	{
		Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.HttpRequestExecutor<bool> sharePointRequestExecutor = GetSharePointRequestExecutor<bool>("GetOfficeGraphEnabled");
		return sharePointRequestExecutor.PerformGetRequestAsync(CreateRequestUri("people/me/settings/isgraphenabled"));
	}

	public Task<object> GetDelveProfileData(string userId, Microsoft.Office.Server.Search.DelveApi.ProfileDataQueryOptions options)
	{
		if (options.IsDirectOnly)
		{
			return GetProfileDirectDataAsync(userId);
		}
		if (options.IsFullProfile)
		{
			return GetProfileFullDataAsync(userId);
		}
		throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidRequest, "Invalid expand options: {0}.", string.Join(",", options.Expands));
	}

	private async Task<object> GetProfileFullDataAsync(string userId)
	{
		string profileFullDataQuery = GetSharePointProfileQuery(userId, "_api/SP.Publishing.PersonMagazine.GetPersonMagazineUserProfileDataForUser");
		try
		{
			using HttpRequestMessage requestMessage = new HttpRequestMessage(HttpMethod.Get, profileFullDataQuery);
			requestMessage.Headers.Add("Accept", "application/json;odata=verbose;charset=utf-8");
			return await httpClient.SendAsyncAndWrapResponse(requestMessage).ConfigureAwait(continueOnCapturedContext: false);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8754583u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "SharePoint Get profile full data REST call failed with exception: {0}.", ex);
			if (ex is Microsoft.Office.Server.Search.DelveApi.MiddleTierException || ex is HttpResponseException)
			{
				throw;
			}
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InternalApiError, "Failed to fetch Delve full profile data.");
		}
	}

	private async Task<object> GetProfileDirectDataAsync(string userId)
	{
		string profileDirectsDataQuery = GetSharePointProfileQuery(userId, "_api/SP.Publishing.PersonMagazine.GetPersonMagazineUserProfileDirectsDataForUser");
		try
		{
			using HttpRequestMessage requestMessage = new HttpRequestMessage(HttpMethod.Get, profileDirectsDataQuery);
			requestMessage.Headers.Add("Accept", "application/json;odata=verbose;charset=utf-8");
			return await httpClient.SendAsyncAndWrapResponse(requestMessage).ConfigureAwait(continueOnCapturedContext: false);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8754584u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "SharePoint Get profile directs data REST call failed with exception: {0}.", ex);
			if (ex is Microsoft.Office.Server.Search.DelveApi.MiddleTierException || ex is HttpResponseException)
			{
				throw;
			}
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InternalApiError, "Failed to fetch Delve profile direct data.");
		}
	}

	private string GetSharePointProfileQuery(string userId, string queryPath)
	{
		string text = queryPath;
		if (userId.ToLower() != "me")
		{
			text += string.Format(CultureInfo.InvariantCulture, "?accountName='{0}'", new object[1] { userId });
		}
		return new Uri(SharePointServerUrl, text).AbsoluteUri;
	}

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.HttpRequestExecutor<T> GetSharePointRequestExecutor<T>(string methodName)
	{
		Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorContext errorContext = new Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorContext(methodName, Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.UserProfileApplicationAuthorizationError, Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.UserProfileApplicationForbiddenError, Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.UserProfileApplicationFailed);
		return new Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.HttpRequestExecutor<T>(httpClient, errorContext);
	}

	private Uri CreateRequestUri(string query)
	{
		return new Uri(SharePointDelveApiServerUrl, query);
	}
}
