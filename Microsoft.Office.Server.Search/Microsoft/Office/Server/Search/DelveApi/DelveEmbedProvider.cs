using System;
using System.Globalization;
using System.Net.Http;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataAccess;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.DocViz;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;
using Microsoft.Office.Server.Search.DelveApi.DataModel;
using Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi;

internal class DelveEmbedProvider
{
	private const string DefaultIconKey = "gen";

	private const string VideoPortalQueryString = "v";

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchDataSource sharePointSearchDataSource;

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.DelveAvailabilityDataSource delveAvailabilityDataSource;

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext delveApiContext;

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.DocViz.IDocVizDataSource docViz;

	internal DelveEmbedProvider(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDataAccessFactory dataAccessFactory)
	{
		docViz = dataAccessFactory.CreateDocViz();
		delveApiContext = dataAccessFactory.CreateDelveApiContext();
		sharePointSearchDataSource = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchDataSource(dataAccessFactory, delveApiContext);
		delveAvailabilityDataSource = new Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.DelveAvailabilityDataSource(dataAccessFactory);
	}

	internal async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem> GetEmbedDocumentRepresentation(Uri url)
	{
		string urlOriginalString = url.OriginalString;
		Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem item = null;
		if (urlOriginalString.Contains(delveApiContext.SharePointServerUrl.AbsoluteUri) || Microsoft.Office.Server.Search.DelveApi.DelveConstants.OneDriveUrlIdentifierRegex.Match(urlOriginalString).Success)
		{
			if (!urlOriginalString.Contains("WopiFrame.aspx"))
			{
				string videoPortalUrl = url.ParseQueryString().Get("v");
				item = (string.IsNullOrEmpty(videoPortalUrl) ? (await GetEmbedDocumentRepresentationByPath(url.GetLeftPart(UriPartial.Path)).ConfigureAwait(continueOnCapturedContext: false)) : (await GetEmbedDocumentRepresentationByPath(videoPortalUrl).ConfigureAwait(continueOnCapturedContext: false)));
			}
			else
			{
				string wacIdFromQueryString = url.ParseQueryString().Get("sourcedoc");
				if (!Guid.TryParse(wacIdFromQueryString, out var uniqueWacGuid))
				{
					string text = string.Format(CultureInfo.InvariantCulture, "The string '{0}' specified in the request is not a valid WAC URL.", new object[1] { url });
					ULS.SendTraceTag(7907222u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, text);
					throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidWACItemURL, text);
				}
				item = await GetEmbedDocumentRepresentationByUniqueId(uniqueWacGuid).ConfigureAwait(continueOnCapturedContext: false);
			}
		}
		return item;
	}

	private Task<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem> GetEmbedDocumentRepresentationByPath(string docPath)
	{
		string queryText = "Path:\"" + docPath + "\"";
		return ExecuteEmbedTask(queryText);
	}

	private Task<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem> GetEmbedDocumentRepresentationByUniqueId(Guid docUniqueGuid)
	{
		string queryText = string.Concat("UniqueId:\"{", docUniqueGuid, "}\"");
		return ExecuteEmbedTask(queryText);
	}

	private async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem> ExecuteEmbedTask(string queryText)
	{
		Task<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem> executeSearchQuery = sharePointSearchDataSource.GetDocumentByQueryText(queryText, null);
		return await ProcessDelveEmbedItem(showDelveLink: await GetDelveAvailabilityStatus().ConfigureAwait(continueOnCapturedContext: false), item: await executeSearchQuery.ConfigureAwait(continueOnCapturedContext: false)).ConfigureAwait(continueOnCapturedContext: false);
	}

	private async Task<bool> GetDelveAvailabilityStatus()
	{
		Task<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceAvailability> task = delveAvailabilityDataSource.GetDelveAvailability();
		try
		{
			await task.ExecuteWithTimeout(1000).ConfigureAwait(continueOnCapturedContext: false);
			if (task.IsCompleted)
			{
				return new Microsoft.Office.Server.Search.DelveApi.DataModel.UserServiceAvailability(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceAvailability.Enabled).Status.Equals(0);
			}
		}
		catch (TimeoutException ex)
		{
			ULS.SendTraceTag(7907223u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "IsDelveEnabled timed out: {0}", ex);
		}
		return false;
	}

	private static string GetContentTypeIcon(Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem item)
	{
		if (Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.FileTypeIconData.FileTypeIcons.ContainsKey(item.FileType))
		{
			return Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.FileTypeIconData.FileTypeIcons[item.FileType];
		}
		if (Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.FileTypeIconData.FileTypeIcons.ContainsKey(item.FileExtension))
		{
			return Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.FileTypeIconData.FileTypeIcons[item.FileExtension];
		}
		if (Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.FileTypeIconData.FileTypeIcons.ContainsKey(item.SecondaryFileExtension))
		{
			return Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.FileTypeIconData.FileTypeIcons[item.SecondaryFileExtension];
		}
		return Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.FileTypeIconData.FileTypeIcons["gen"];
	}

	private async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem> ProcessDelveEmbedItem(Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem item, bool showDelveLink)
	{
		if (item == null)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierNotFoundException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ItemNotFound, "Item not found.");
		}
		if (item.Title == null || item.ItemType == null || item.Location == null || item.LocationUrl == null)
		{
			ULS.SendTraceTag(7907224u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Embed is not generated since item doesn't meet minimum bar");
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ContentToEmbedNotFound, "Embed is not generated since item doesn't meet minimum bar");
		}
		Task<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.Preview> task = docViz.GetDocVizPreview(item.DocVizRequestParameters);
		try
		{
			await task.ExecuteWithTimeout(2500).ConfigureAwait(continueOnCapturedContext: false);
			if (task.IsCompleted)
			{
				item.DocumentPreview = task.Result;
			}
		}
		catch (TimeoutException ex)
		{
			ULS.SendTraceTag(7907225u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "DocViz request timed out when requested for Delve Embed: {0}", ex);
		}
		item.ItemIcon = GetContentTypeIcon(item);
		if (showDelveLink)
		{
			if (!string.IsNullOrEmpty(delveApiContext.UserDisplayName) && !string.IsNullOrEmpty(delveApiContext.UserName))
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.DelveLink delveLink = new Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.DelveLink();
				delveLink.PesronalizedDelveText = string.Format(DelveEmbedStrings.L_DelveLink_Text, delveApiContext.UserDisplayName);
				delveLink.DelvePersonPageLink = new Uri($"{delveApiContext.SharePointServerUrl.AbsoluteUri}_layouts/15/me.aspx?p={delveApiContext.UserName}");
				item.DelveLinkEssentials = delveLink;
			}
			else
			{
				ULS.SendTraceTag(7907226u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Delve link is not added to Delve Embed since User name or mail is not available");
			}
		}
		Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.DelveEmbedHtml delveEmbedHtml = new Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.DelveEmbedHtml(item);
		item.EmbedHtml = delveEmbedHtml.TransformText();
		return item;
	}
}
