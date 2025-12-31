using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Net;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataModel;
using Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;
using Microsoft.Office.Server.Search.DelveApi.DataModel.Tags;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;

internal sealed class DataTableSearchResult : Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchResult
{
	private readonly DataTable resultsTable;

	public DataTableSearchResult(DataTable resultsTable)
	{
		this.resultsTable = resultsTable;
	}

	public override IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> ParsePeople()
	{
		if (resultsTable == null)
		{
			return null;
		}
		IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> list = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.User>();
		foreach (DataRow item in resultsTable.Rows.Cast<DataRow>())
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.User user = CreateUserFromSearchRow(item);
			if (user != null)
			{
				list.Add(user);
			}
		}
		return list;
	}

	public override IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> ParseContentItems(bool processEdges = true)
	{
		if (resultsTable == null)
		{
			return new Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem[0];
		}
		IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> list = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>();
		foreach (DataRow item in resultsTable.Rows.Cast<DataRow>())
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem contentItem = CreateContentItemFromSearchRow(item);
			if (contentItem != null)
			{
				list.Add(contentItem);
			}
		}
		return list;
	}

	public override IList<Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag> ParseActivityTags()
	{
		if (resultsTable == null)
		{
			return new Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag[0];
		}
		return (from DataRow row in resultsTable.Rows
			select CreateActivityTagFromSearchRow(row)).ToArray();
	}

	public override IList<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem> ParseEmbedItems()
	{
		if (resultsTable == null)
		{
			return new Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem[0];
		}
		IList<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem> list = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem>();
		foreach (DataRow item in resultsTable.Rows.Cast<DataRow>())
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem embedItem = CreateEmbedItemFromSearchRow(item);
			if (embedItem != null)
			{
				list.Add(embedItem);
			}
		}
		return list;
	}

	public override IDictionary<ulong, IList<string>> ParseTags()
	{
		if (resultsTable == null)
		{
			return null;
		}
		Dictionary<ulong, IList<string>> dictionary = new Dictionary<ulong, IList<string>>();
		foreach (DataRow item in resultsTable.Rows.Cast<DataRow>())
		{
			CreateTagsFromSearchRow(item, dictionary);
		}
		return dictionary;
	}

	public override IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.Edge> ParseTagEdges()
	{
		if (resultsTable == null)
		{
			return null;
		}
		List<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.Edge> list = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.Edge>();
		foreach (DataRow item in resultsTable.Rows.Cast<DataRow>())
		{
			list.AddRange(CreateTagEdgesFromSearchRow(item));
		}
		return list;
	}

	public override ulong? ParseActivityTagId()
	{
		if (resultsTable == null || resultsTable.Rows.Count == 0)
		{
			return null;
		}
		if (resultsTable.Rows.Count > 1)
		{
			ULS.SendTraceTag(8402528u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Unexpected, "ParseActivityTagId: Result contains more than one Activity tag item when searching by title.");
		}
		DataRow fields = resultsTable.Rows[0];
		return CreateActivityTagIdFromSearchRow(fields);
	}

	public override void ParseOrgData(Microsoft.Office.Server.Search.DelveApi.DataModel.User user, Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties personProperties)
	{
		if (resultsTable == null)
		{
			return;
		}
		foreach (DataRow item in resultsTable.Rows.Cast<DataRow>())
		{
			AddUserOrgDataFromSearchRow(item, user, personProperties);
		}
	}

	protected override string GetStringValue(object source, string propertyName, bool safeExtract = true)
	{
		DataRow dataRow = (DataRow)source;
		if (safeExtract && !dataRow.Table.Columns.Contains(propertyName))
		{
			return null;
		}
		return dataRow.Field<string>(propertyName);
	}

	protected override bool GetBooleanValue(object source, string propertyName, bool defaultValue)
	{
		DataRow dataRow = (DataRow)source;
		if (!dataRow.Table.Columns.Contains(propertyName))
		{
			return defaultValue;
		}
		bool? flag = dataRow.Field<bool?>(propertyName);
		if (!flag.HasValue)
		{
			return defaultValue;
		}
		return flag.Value;
	}

	protected override long GetLongValue(object source, string propertyName)
	{
		DataRow dataRow = (DataRow)source;
		long result = 0L;
		if (!dataRow.Table.Columns.Contains(propertyName))
		{
			return result;
		}
		long? num = dataRow.Field<long?>(propertyName);
		if (!num.HasValue)
		{
			return result;
		}
		return num.Value;
	}

	protected override DateTime GetDateTimeValue(object source, string propertyName)
	{
		DataRow dataRow = (DataRow)source;
		DateTime minValue = DateTime.MinValue;
		if (!dataRow.Table.Columns.Contains(propertyName))
		{
			return minValue;
		}
		DateTime? dateTime = dataRow.Field<DateTime?>(propertyName);
		if (!dateTime.HasValue)
		{
			return minValue;
		}
		return dateTime.Value;
	}

	protected override bool SafeGetObjectValue(object source, string propertyName, out object value, StringComparison propertyComparison = StringComparison.InvariantCulture)
	{
		DataRow dataRow = (DataRow)source;
		if (dataRow.Table.Columns.Contains(propertyName) && !dataRow.IsNull(propertyName))
		{
			value = dataRow[propertyName];
			return true;
		}
		value = null;
		return false;
	}

	protected override string GeneratePreviewUrl(string siteId, string webId, string uniqueId, ulong docId, string token)
	{
		string text = base.SharePointUri;
		if (!text.EndsWith("/"))
		{
			text += "/";
		}
		return string.Format(CultureInfo.InvariantCulture, "{0}_layouts/15/getpreview.ashx?guidSite={1}&guidWeb={2}&guidFile={3}&docId={4}&metadataToken={5}&clienttype={6}", text, WebUtility.UrlEncode(siteId), WebUtility.UrlEncode(webId), WebUtility.UrlEncode(uniqueId), docId, WebUtility.UrlEncode(token), base.ApiContext.ClientType);
	}
}
