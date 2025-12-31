using System;
using System.Collections.Generic;
using System.Globalization;
using System.Net.Http;
using System.Threading.Tasks;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi;
using Microsoft.Office.Server.Search.DelveApi.DataAccess;
using Microsoft.Office.Server.Search.DelveApi.DataModel;
using Microsoft.Office.Server.Search.DelveEmbed.DataAccess;
using Microsoft.Office.Server.Search.DelveEmbed.DataAccess.DocViz;
using Microsoft.Office.Server.Search.DelveEmbed.DataAccess.SharePoint;
using Microsoft.Office.Server.Search.DelveEmbed.DataModel;

namespace Microsoft.Office.Server.Search.DelveEmbed;

internal class DelveEmbedProviderVersion1
{
	private const string DefaultIconKey = "gen";

	private const string VideoPortalQueryString = "v";

	private const string RedirectUri = "{0}_layouts/15/email.ashx?url={1}&id={2}&linkType={3}&sourceType=DelveEmbed";

	private const string MyInUrl = "-my";

	private readonly Microsoft.Office.Server.Search.DelveEmbed.DataAccess.SharePoint.SharePointSearchDataSource sharePointSearchDataSource;

	private readonly Microsoft.Office.Server.Search.DelveEmbed.DataAccess.DocViz.SharePointDocVizDataSource sharePointDocVizDataSource;

	private readonly Microsoft.Office.Server.Search.DelveEmbed.DataAccess.DelveEmbedContext delveEmbedContext;

	private Microsoft.Office.Server.Search.DelveApi.MiddleTierApi middleTierApi;

	internal DelveEmbedProviderVersion1(Microsoft.Office.Server.Search.DelveEmbed.DataAccess.DelveEmbedContext delveEmbedContext)
	{
		this.delveEmbedContext = delveEmbedContext;
		sharePointDocVizDataSource = new Microsoft.Office.Server.Search.DelveEmbed.DataAccess.DocViz.SharePointDocVizDataSource(this.delveEmbedContext.SharePointServerUrl);
		sharePointSearchDataSource = new Microsoft.Office.Server.Search.DelveEmbed.DataAccess.SharePoint.SharePointSearchDataSource(this.delveEmbedContext);
	}

	internal async Task<Microsoft.Office.Server.Search.DelveEmbed.DataModel.EmbedItem> GetEmbedDocumentRepresentation(Uri url)
	{
		string urlOriginalString = url.OriginalString;
		if (urlOriginalString.Contains(delveEmbedContext.SharePointServerUrl.AbsoluteUri) || Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedConstants.OneDriveUrlIdentifierRegex.Match(urlOriginalString).Success || urlOriginalString.Contains(delveEmbedContext.SharePointServerUrl.AbsoluteUri.Replace("-my", string.Empty)))
		{
			Microsoft.Office.Server.Search.DelveEmbed.DataModel.EmbedItem item;
			if (!urlOriginalString.Contains("WopiFrame.aspx"))
			{
				string videoPortalUrl = url.ParseQueryString().Get("v");
				item = (string.IsNullOrEmpty(videoPortalUrl) ? (await GetEmbedDocumentRepresentationByPathAsync(url.GetLeftPart(UriPartial.Path)).ConfigureAwait(continueOnCapturedContext: false)) : (await GetEmbedDocumentRepresentationByPathAsync(videoPortalUrl).ConfigureAwait(continueOnCapturedContext: false)));
			}
			else
			{
				string wacIdFromQueryString = url.ParseQueryString().Get("sourcedoc");
				if (!Guid.TryParse(wacIdFromQueryString, out var uniqueWacGuid))
				{
					string message = string.Format(CultureInfo.InvariantCulture, "The string '{0}' specified in the request is not a valid WAC URL.", new object[1] { url });
					throw new Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedBadRequestException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.InvalidWACItemURL, message);
				}
				item = await GetEmbedDocumentRepresentationByUniqueIdAsync(uniqueWacGuid).ConfigureAwait(continueOnCapturedContext: false);
			}
			return item;
		}
		string message2 = string.Format(CultureInfo.InvariantCulture, "The string '{0}' specified in the request does not belong to a valid domain supported by DelveEmbed.", new object[1] { url });
		throw new Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedBadRequestException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.InvalidItemURL, message2);
	}

	internal string CreateDelveEmbedRedirectLink(string incomingUrl, int linkType)
	{
		if (!string.IsNullOrEmpty(incomingUrl) && (linkType >= 0 || linkType <= 4))
		{
			Guid guid = ULS.CorrelationGet();
			return string.Format(CultureInfo.InvariantCulture, "{0}_layouts/15/email.ashx?url={1}&id={2}&linkType={3}&sourceType=DelveEmbed", delveEmbedContext.SharePointServerUrl.AbsoluteUri, delveEmbedContext.DelveEmbedRequestContext.Server.UrlEncode(incomingUrl), guid, (Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedLinkType)linkType);
		}
		return Uri.EscapeUriString(incomingUrl);
	}

	private static string GetContentTypeIcon(Microsoft.Office.Server.Search.DelveEmbed.DataModel.EmbedItem item)
	{
		if (Microsoft.Office.Server.Search.DelveEmbed.DataModel.FileTypeIconData.FileTypeIcons.ContainsKey(item.FileType))
		{
			return Microsoft.Office.Server.Search.DelveEmbed.DataModel.FileTypeIconData.FileTypeIcons[item.FileType];
		}
		if (Microsoft.Office.Server.Search.DelveEmbed.DataModel.FileTypeIconData.FileTypeIcons.ContainsKey(item.FileExtension))
		{
			return Microsoft.Office.Server.Search.DelveEmbed.DataModel.FileTypeIconData.FileTypeIcons[item.FileExtension];
		}
		if (Microsoft.Office.Server.Search.DelveEmbed.DataModel.FileTypeIconData.FileTypeIcons.ContainsKey(item.SecondaryFileExtension))
		{
			return Microsoft.Office.Server.Search.DelveEmbed.DataModel.FileTypeIconData.FileTypeIcons[item.SecondaryFileExtension];
		}
		return Microsoft.Office.Server.Search.DelveEmbed.DataModel.FileTypeIconData.FileTypeIcons["gen"];
	}

	private async Task<Microsoft.Office.Server.Search.DelveEmbed.DataModel.EmbedItem> ExecuteEmbedTaskAsync(string queryText)
	{
		Task<Microsoft.Office.Server.Search.DelveEmbed.DataModel.EmbedItem> executeSearchQuery = sharePointSearchDataSource.GetDocumentByQueryTextAsync(queryText);
		return await ProcessDelveEmbedItem(showDelveLink: await GetDelveAvailabilityStatusAsync().ConfigureAwait(continueOnCapturedContext: false), item: await executeSearchQuery.ConfigureAwait(continueOnCapturedContext: false)).ConfigureAwait(continueOnCapturedContext: false);
	}

	private async Task<Microsoft.Office.Server.Search.DelveEmbed.DataModel.EmbedItem> GetEmbedDocumentRepresentationByPathAsync(string docPath)
	{
		string pathQueryText = "Path:\"" + docPath + "\"";
		return await ExecuteEmbedTaskAsync(pathQueryText).ConfigureAwait(continueOnCapturedContext: false);
	}

	private async Task<Microsoft.Office.Server.Search.DelveEmbed.DataModel.EmbedItem> GetEmbedDocumentRepresentationByUniqueIdAsync(Guid docUniqueGuid)
	{
		string uniqueIdQueryText = string.Concat("UniqueId:\"{", docUniqueGuid, "}\"");
		return await ExecuteEmbedTaskAsync(uniqueIdQueryText).ConfigureAwait(continueOnCapturedContext: false);
	}

	private async Task<bool> GetDelveAvailabilityStatusAsync()
	{
		Guid originalCorrelationId = ULS.CorrelationGet();
		Microsoft.Office.Server.Search.DelveApi.DataAccess.IDataAccessFactory delveAPIDataAccessFactory = new Microsoft.Office.Server.Search.DelveApi.DataAccess.DataAccessFactory(HttpContext.Current);
		middleTierApi = new Microsoft.Office.Server.Search.DelveApi.MiddleTierApi(delveAPIDataAccessFactory);
		Task<Microsoft.Office.Server.Search.DelveApi.DataModel.UserServiceAvailability> task = middleTierApi.GetDelveAvailabilityStatus();
		try
		{
			int num = default(int);
			_ = num;
			_ = 0;
			try
			{
				await task.ExecuteWithTimeout(1000).ConfigureAwait(continueOnCapturedContext: false);
				if (task.IsCompleted)
				{
					return task.Result.Status.Equals(0);
				}
			}
			catch (TimeoutException ex)
			{
				ULS.SendTraceTag(8409740u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "IsDelveEnabled timed out: {0}", ex);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(8409741u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "Exception caught in IsDelveEnabled call: {0}", ex2);
			}
		}
		finally
		{
			ULS.CorrelationCloseExistingAndStartNew(originalCorrelationId);
		}
		return false;
	}

	private async Task<Microsoft.Office.Server.Search.DelveEmbed.DataModel.EmbedItem> ProcessDelveEmbedItem(Microsoft.Office.Server.Search.DelveEmbed.DataModel.EmbedItem item, bool showDelveLink)
	{
		if (item == null)
		{
			throw new Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedNotFoundException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.ItemNotFound, "Item not found.");
		}
		if (item.Title == null || item.ItemType == null || item.Location == null || item.LocationUrl == null)
		{
			throw new Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedBadRequestException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.ContentToEmbedNotFound, "Embed is not generated since item doesn't meet minimum bar");
		}
		List<string> supportedTypes = sharePointDocVizDataSource.GetSupportedTypes();
		if (item.DocVizRequestParameters != null && supportedTypes != null && supportedTypes.Contains(item.FileType))
		{
			ULS.SendTraceTag(8708127u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Verbose, "File type: {0} is supported by DocViz", item.FileType);
			Task<Microsoft.Office.Server.Search.DelveEmbed.DataModel.Preview> task = sharePointDocVizDataSource.GetDocVizPreview(item.DocVizRequestParameters);
			try
			{
				await task.ExecuteWithTimeout(2500).ConfigureAwait(continueOnCapturedContext: false);
				if (task.IsCompleted)
				{
					item.DocVizPreview = task.Result;
				}
			}
			catch (TimeoutException ex)
			{
				ULS.SendTraceTag(8409742u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "DocViz request timed out when requested for Delve Embed: {0}", ex);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(8409743u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "Caught exception while requesting Docviz for Delve Embed: {0}", ex2);
			}
			if (item.DocVizRequestParameters.GuidSite != null && item.DocVizRequestParameters.GuidWeb != null && item.DocVizRequestParameters.GuidFile != null && item.DocVizRequestParameters.DocId != null)
			{
				item.DocumentPreviewURL = sharePointDocVizDataSource.ConstructDocVizRequestUrl(item.DocVizRequestParameters, "DelveEmbed", isForJSONOutput: true);
			}
		}
		else
		{
			ULS.SendTraceTag(8708128u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "Document preview is not requested as file type: {0} is not supported by DocViz", item.FileType);
		}
		item.ItemIcon = GetContentTypeIcon(item);
		if (showDelveLink)
		{
			if (!string.IsNullOrEmpty(delveEmbedContext.UserDisplayName) && !string.IsNullOrEmpty(delveEmbedContext.UserName))
			{
				Microsoft.Office.Server.Search.DelveEmbed.DataModel.DelveLink delveLink = new Microsoft.Office.Server.Search.DelveEmbed.DataModel.DelveLink();
				delveLink.PesronalizedDelveText = string.Format(Microsoft.Office.Server.Search.DelveEmbed.DataModel.DelveEmbedStrings.DelveLinkText, delveEmbedContext.UserDisplayName);
				delveLink.DelvePersonPageLink = new Uri(string.Format("{0}_layouts/15/me.aspx?p={1}&origin={2}", delveEmbedContext.SharePointServerUrl.AbsoluteUri, delveEmbedContext.UserName, "DelveEmbed"));
				item.DelveLinkEssentials = delveLink;
			}
			else
			{
				ULS.SendTraceTag(8409744u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "Delve link is not added to Delve Embed since User name or mail is not available");
			}
		}
		Microsoft.Office.Server.Search.DelveEmbed.DataModel.DelveEmbedHtml delveEmbedHtml = new Microsoft.Office.Server.Search.DelveEmbed.DataModel.DelveEmbedHtml(item, this);
		item.EmbedHtml = delveEmbedHtml.TransformText();
		return item;
	}
}
