using System;
using System.Net;
using System.Threading.Tasks;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.DelveEmbed;
using Microsoft.Office.Server.Search.DelveEmbed.DataModel;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.WebServices;

public sealed class DelveEmbedHandler : HttpTaskAsyncHandler
{
	private Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedExecutor executor;

	public override bool IsReusable => true;

	public override async Task ProcessRequestAsync(HttpContext context)
	{
		using (new SPMonitoredScope("DelveEmbed_ProcessRequest", TraceSeverity.Medium))
		{
			ThrowIfNotSPO();
			ThrowIfNotFlighted();
			ThrowIfNotAuthorized();
			try
			{
				string version = GetParameterValue<string>(context, "version");
				if (!string.IsNullOrEmpty(version))
				{
					ULS.SendTraceTag(8409797u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "DelveEmbed is requested with version {0}.", version);
					if (!int.TryParse(version, out var versionNumber))
					{
						throw new Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedBadRequestException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.IncorrectApiVersionFormat, "Incorrect API version format");
					}
					if (versionNumber < 1 || versionNumber > 1)
					{
						throw new Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedClientErrorException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.UnsupportedVersionRequested, "Unsupported version requested");
					}
					await GetDelveEmbedAsync(context, versionNumber).ConfigureAwait(continueOnCapturedContext: false);
				}
				else
				{
					await GetDelveEmbedAsync(context, 1).ConfigureAwait(continueOnCapturedContext: false);
				}
			}
			catch (Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedException ex)
			{
				Microsoft.Office.Server.Search.DelveEmbed.Extensions.CreateExceptionResponseAndLogIt(context, ex.HttpStatusCode, ex.Message, ex.ErrorCode);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(8409798u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Unexpected, "DelveEmbed unexpected exception {0}.", ex2);
				Microsoft.Office.Server.Search.DelveEmbed.Extensions.CreateExceptionResponseAndLogIt(context, HttpStatusCode.InternalServerError, "Unexpected exception occured during embed call", Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.UnexpectedFailure);
			}
		}
	}

	public override void ProcessRequest(HttpContext context)
	{
		throw new Exception("ProcessRequest method is not implemented.");
	}

	private async Task GetDelveEmbedAsync(HttpContext context, int version)
	{
		string url = GetParameterValue<string>(context, "url");
		if (string.IsNullOrEmpty(url))
		{
			throw new Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedBadRequestException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.URLNotFoundInDelveEmbedRequest, "Embed request doesn't have a url query string");
		}
		executor = new Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedExecutor(HttpContext.Current);
		Microsoft.Office.Server.Search.DelveEmbed.DataModel.EmbedItem embedItem = await executor.GetEmbedDataAsync(version, new Uri(url)).ConfigureAwait(continueOnCapturedContext: false);
		if (embedItem != null)
		{
			Microsoft.Office.Server.Search.DelveEmbed.Extensions.CreateResponse(context, embedItem, HttpStatusCode.OK);
			return;
		}
		throw new Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedInternalServerErrorException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.EmbedNotGeneratedForUnexpectedReason, "Embed is not generated");
	}

	private T GetParameterValue<T>(HttpContext context, string name)
	{
		try
		{
			return SPRequestParameterUtility.GetValue<T>(context.Request, name);
		}
		catch (Exception)
		{
			throw new Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedBadRequestException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.InvalidRequest, "Exception while parsing query string");
		}
	}

	private void ThrowIfNotSPO()
	{
		if (!Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo())
		{
			ULS.SendTraceTag(8409799u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "DelveEmbed is called in non SPO environment");
			throw new NotImplementedException();
		}
	}

	private void ThrowIfNotFlighted()
	{
		SPContext current = SPContext.Current;
		if (current == null)
		{
			throw new NullReferenceException("spContext");
		}
		if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DelveEmbed))
		{
			ULS.SendTraceTag(8409800u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "DelveEmbed feature is not enabled. Returining not implemented exception");
			throw new NotImplementedException();
		}
	}

	private void ThrowIfNotAuthorized()
	{
		SPContext current = SPContext.Current;
		if (current == null)
		{
			throw new NullReferenceException("spContext");
		}
		if (current.Web.CurrentUser == null)
		{
			ULS.SendTraceTag(8409801u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "Access denied calling DelveEmbed");
			throw new UnauthorizedAccessException();
		}
	}
}
