using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveEmbed.DataModel;

namespace Microsoft.Office.Server.Search.DelveEmbed.DataAccess.SharePoint;

internal class SharePointSearchDataSource
{
	private Microsoft.Office.Server.Search.DelveEmbed.DataAccess.SharePoint.SharePointOmSearch sharePointSearchOm;

	private Microsoft.Office.Server.Search.DelveEmbed.DataAccess.DelveEmbedContext delveEmbedContext;

	public SharePointSearchDataSource(Microsoft.Office.Server.Search.DelveEmbed.DataAccess.DelveEmbedContext delveEmbedContext)
	{
		this.delveEmbedContext = delveEmbedContext;
		sharePointSearchOm = new Microsoft.Office.Server.Search.DelveEmbed.DataAccess.SharePoint.SharePointOmSearch(delveEmbedContext);
	}

	public async Task<Microsoft.Office.Server.Search.DelveEmbed.DataModel.EmbedItem> GetDocumentByQueryTextAsync(string queryText)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			_ = num;
			_ = 0;
			try
			{
				ULS.SendTraceTag(8409762u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "GetDocumentByQueryText({0}) start.", queryText);
				Microsoft.Office.Server.Search.DelveEmbed.DataAccess.SharePoint.SharePointSearchQuery query = Microsoft.Office.Server.Search.DelveEmbed.DataAccess.SharePoint.SharePointSearchQuery.CreateContentQuery(queryText);
				Microsoft.Office.Server.Search.DelveEmbed.DataAccess.SharePoint.SharePointSearchResult embedItemSearchResult = await sharePointSearchOm.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false);
				if (embedItemSearchResult != null)
				{
					IList<Microsoft.Office.Server.Search.DelveEmbed.DataModel.EmbedItem> list = embedItemSearchResult.ParseEmbedItems();
					if (list.Count == 0)
					{
						throw new Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.ItemNotFound, "Requested content is not found by search", HttpStatusCode.NotFound);
					}
					if (list.Count > 1)
					{
						ULS.SendTraceTag(8409763u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "Found {0} documents with queryText {1}. Expected 1.", list.Count, queryText);
					}
					return list.First();
				}
				throw new Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedInternalServerErrorException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.SearchFailedWithNoResults, "No search result returned for this request");
			}
			catch (Exception ex)
			{
				if (ex is Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedException)
				{
					throw;
				}
				ULS.SendTraceTag(8409792u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "Search related exception thrown: {0}", ex);
				throw new Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.SearchFailed, "Search related failure happened", HttpStatusCode.NotFound);
			}
		}
		finally
		{
			ULS.SendTraceTag(8409793u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "GetDocumentByQueryText end.");
		}
	}
}
