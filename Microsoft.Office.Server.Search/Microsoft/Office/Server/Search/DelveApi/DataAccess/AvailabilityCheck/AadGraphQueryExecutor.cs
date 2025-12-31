using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Net;
using System.Runtime.Serialization.Json;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck;

internal sealed class AadGraphQueryExecutor : Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.IAadGraphQueryExecutor
{
	private const string GraphApiUserUriFormat = "https://{0}/{1}/users/{2}?api-version=1.5";

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient aadGraphHttpClient;

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.IServiceFabricUtilities serviceFabricUtilities;

	public AadGraphQueryExecutor(Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient httpClient, Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.IServiceFabricUtilities utilities)
	{
		aadGraphHttpClient = httpClient;
		serviceFabricUtilities = utilities;
	}

	public Task<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphUser> GetUserProfileAsync()
	{
		HttpWebRequest userProfileWebRequest = GetUserProfileWebRequest();
		return GetUserProfileAsync(userProfileWebRequest);
	}

	public async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphUser> GetUserProfileAsync(HttpWebRequest httpWebRequest)
	{
		Stopwatch stopwatch = Stopwatch.StartNew();
		try
		{
			int num = default(int);
			_ = num;
			_ = 0;
			try
			{
				ULS.SendTraceTag(7444512u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "AadGraphQueryExecutor.GetUserProfile: Started.");
				return await ExecuteGraphQueryAsync<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphUser>(httpWebRequest).ConfigureAwait(continueOnCapturedContext: false);
			}
			catch (Exception ex)
			{
				if (ex is Microsoft.Office.Server.Search.DelveApi.MiddleTierException)
				{
					throw;
				}
				string output = string.Format(CultureInfo.InvariantCulture, "AadGraphQueryExecutor.GetUserProfileAsync: Failed. Exception: msg[{0}] stackTrace=[{1}]", new object[2] { ex.Message, ex.StackTrace });
				ULS.SendTraceTag(7444513u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, output);
				string message = $"Failed to execute AAD query: {ex.Message}";
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.AadQueryFailed, message);
			}
		}
		finally
		{
			stopwatch.Stop();
			string output2 = string.Format(CultureInfo.InvariantCulture, "AadGraphQueryExecutor.GetUserProfileAsync: Ended. RunningTime: [{0}]", new object[1] { stopwatch.ElapsedMilliseconds });
			ULS.SendTraceTag(7444514u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, output2);
		}
	}

	public HttpWebRequest GetUserProfileWebRequest()
	{
		string graphQueryUrl;
		string authenticationRealm = BuildGraphQuery(out graphQueryUrl);
		return Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AadGraphHttpClient.GetHttpWebRequest("GET", graphQueryUrl, authenticationRealm, null);
	}

	private string BuildGraphQuery(out string graphQueryUrl)
	{
		string authenticationRealm = serviceFabricUtilities.AuthenticationRealm;
		string userPrincipalName = serviceFabricUtilities.UserPrincipalName;
		string aadGraphEndpoint = serviceFabricUtilities.GetAadGraphEndpoint();
		graphQueryUrl = string.Format(CultureInfo.InvariantCulture, "https://{0}/{1}/users/{2}?api-version=1.5", new object[3] { aadGraphEndpoint, authenticationRealm, userPrincipalName });
		return authenticationRealm;
	}

	private async Task<T> ExecuteGraphQueryAsync<T>(HttpWebRequest webRequest)
	{
		Stopwatch stopwatch = Stopwatch.StartNew();
		try
		{
			int num = default(int);
			_ = num;
			_ = 0;
			try
			{
				ULS.SendTraceTag(7444515u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "AadGraphQueryExecutor.ExecuteGraphQuery: Started.");
				Guid originalCorrelationId = ULS.CorrelationGet();
				try
				{
					using Stream stream = await ((Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AadGraphHttpClient)aadGraphHttpClient).SendAsync(webRequest).ConfigureAwait(continueOnCapturedContext: false);
					DataContractJsonSerializer dataContractJsonSerializer = new DataContractJsonSerializer(typeof(T));
					return (T)dataContractJsonSerializer.ReadObject(stream);
				}
				finally
				{
					ULS.CorrelationCloseExistingAndStartNew(originalCorrelationId);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(output: string.Format(CultureInfo.InvariantCulture, "AadGraphQueryExecutor.ExecuteGraphQuery: Failed. QueryURL: [{0}], Exception: msg[{1}] stackTrace=[{2}]", new object[3] { webRequest.RequestUri, ex.Message, ex.StackTrace }), tagID: 7444544u, categoryID: ULSCat.msoulscat_SEARCH_DelveMiddleTier, level: ULSTraceLevel.Medium);
				throw;
			}
		}
		finally
		{
			ULS.SendTraceTag(output: string.Format(CultureInfo.InvariantCulture, "AadGraphQueryExecutor.ExecuteGraphQuery: Ended. RunningTime: [{0}]", new object[1] { stopwatch.ElapsedMilliseconds }), tagID: 7444545u, categoryID: ULSCat.msoulscat_SEARCH_DelveMiddleTier, level: ULSTraceLevel.Medium);
		}
	}
}
