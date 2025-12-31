using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataModel;
using Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;
using Microsoft.Office.Server.Search.DelveApi.DataModel.Tags;
using Microsoft.Office.Server.Search.DelveApi.REST;
using Microsoft.Office.Server.Search.DelveApi.Utils;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult;

[DataContract]
internal sealed class JsonSearchResult : Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchResult
{
	private IEnumerable<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.SimpleDataRow> resultRows;

	[DataMember(Name = "PrimaryQueryResult")]
	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.QueryResult PrimaryQuery { get; set; }

	[DataMember(Name = "Properties")]
	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonArrayWrapper<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.KeyValue> PropertiesWrapper { get; set; }

	[DataMember]
	public int ElapsedTime { get; set; }

	public IEnumerable<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.KeyValue> Properties => PropertiesWrapper.Array;

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonRelevantResults GetResultsFromPrimaryQuery()
	{
		if (PrimaryQuery == null)
		{
			return null;
		}
		return PrimaryQuery.RelevantResults;
	}

	public override string ToString()
	{
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonRelevantResults resultsFromPrimaryQuery = GetResultsFromPrimaryQuery();
		if (resultsFromPrimaryQuery != null)
		{
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.SimpleDataTable table = resultsFromPrimaryQuery.Table;
			if (table != null)
			{
				Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.SimpleDataRow[] rows = table.Rows;
				return string.Format(CultureInfo.InvariantCulture, "SearchResult: {0} result(s)", new object[1] { rows.Length });
			}
		}
		return "SearchResult: Nothing";
	}

	public override IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> ParsePeople()
	{
		if (!CheckForEmptyResult())
		{
			return null;
		}
		IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> list = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.User>();
		foreach (Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.SimpleDataRow resultRow in resultRows)
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.User user = CreateUserFromSearchRow(resultRow.Fields);
			if (user != null)
			{
				list.Add(user);
			}
		}
		return list;
	}

	public override IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> ParseContentItems(bool processEdges = true)
	{
		if (!CheckForEmptyResult())
		{
			return new Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem[0];
		}
		IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> list = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>();
		foreach (Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.SimpleDataRow resultRow in resultRows)
		{
			if (resultRow != null)
			{
				Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.KeyValue[] fields = resultRow.Fields;
				Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem contentItem = CreateContentItemFromSearchRow(fields);
				if (contentItem != null)
				{
					list.Add(contentItem);
				}
			}
		}
		if (resultRows.Any() && !list.Any())
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ResultsContainedNoValidItems, "Documents returned from search did not contain the required properties.", HttpStatusCode.InternalServerError);
		}
		return list;
	}

	public override IList<Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag> ParseActivityTags()
	{
		if (!CheckForEmptyResult())
		{
			return new Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag[0];
		}
		return resultRows.Select((Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.SimpleDataRow r) => CreateActivityTagFromSearchRow(r.Fields)).ToArray();
	}

	public override IList<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem> ParseEmbedItems()
	{
		if (!CheckForEmptyResult())
		{
			return new Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem[0];
		}
		IList<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem> list = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem>();
		foreach (Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.SimpleDataRow resultRow in resultRows)
		{
			if (resultRow != null)
			{
				Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.KeyValue[] fields = resultRow.Fields;
				Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem embedItem = CreateEmbedItemFromSearchRow(fields);
				if (embedItem != null)
				{
					list.Add(embedItem);
				}
			}
		}
		if (resultRows.Any() && !list.Any())
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ResultsContainedNoValidItems, "Documents returned from search did not contain the required properties.", HttpStatusCode.InternalServerError);
		}
		return list;
	}

	public override IDictionary<ulong, IList<string>> ParseTags()
	{
		if (!CheckForEmptyResult())
		{
			return null;
		}
		Dictionary<ulong, IList<string>> dictionary = new Dictionary<ulong, IList<string>>();
		foreach (Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.SimpleDataRow resultRow in resultRows)
		{
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.KeyValue[] fields = resultRow.Fields;
			CreateTagsFromSearchRow(fields, dictionary);
		}
		return dictionary;
	}

	public override ulong? ParseActivityTagId()
	{
		if (!CheckForEmptyResult())
		{
			return null;
		}
		if (resultRows.Count() > 1)
		{
			ULS.SendTraceTag(8402573u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Unexpected, "ParseActivityTagId: Result contains more than one Activity tag item when searching by title.");
		}
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.KeyValue[] fields = resultRows.First().Fields;
		return CreateActivityTagIdFromSearchRow(fields);
	}

	public override IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.Edge> ParseTagEdges()
	{
		if (!CheckForEmptyResult())
		{
			return null;
		}
		return resultRows.SelectMany((Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.SimpleDataRow row) => CreateTagEdgesFromSearchRow(row.Fields)).ToList();
	}

	public override void ParseOrgData(Microsoft.Office.Server.Search.DelveApi.DataModel.User user, Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties personProperties)
	{
		if (!CheckForEmptyResult())
		{
			return;
		}
		foreach (Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.SimpleDataRow resultRow in resultRows)
		{
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.KeyValue[] fields = resultRow.Fields;
			AddUserOrgDataFromSearchRow(fields, user, personProperties);
		}
		if (user.WorkingWith != null)
		{
			user.WorkingWith = user.WorkingWith.OrderByDescending((Microsoft.Office.Server.Search.DelveApi.DataModel.User x) => x.SortRank).ToList();
			if (user.CommonColleagues != null)
			{
				user.CommonColleagues = user.CommonColleagues.OrderByDescending((Microsoft.Office.Server.Search.DelveApi.DataModel.User x) => x.SortRank).ToList();
				user.CommonColleagues = user.CommonColleagues.Intersect(user.WorkingWith, new Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.UserByIdComparer()).ToList();
			}
		}
		if (user.RelatedPeople != null)
		{
			user.RelatedPeople = user.RelatedPeople.OrderByDescending((Microsoft.Office.Server.Search.DelveApi.DataModel.User x) => x.SortRank).ToList();
		}
	}

	private bool CheckForEmptyResult()
	{
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonRelevantResults resultsFromPrimaryQuery = GetResultsFromPrimaryQuery();
		if (resultsFromPrimaryQuery == null)
		{
			return false;
		}
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.SimpleDataTable table = resultsFromPrimaryQuery.Table;
		if (table == null)
		{
			return false;
		}
		ICollection<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.SimpleDataRow> rows = table.Rows;
		if (rows == null || rows.Count == 0)
		{
			return false;
		}
		resultRows = rows;
		return true;
	}

	protected override string GetStringValue(object source, string propertyName, bool safeExtract = true)
	{
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.KeyValue[] keyValues = (Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.KeyValue[])source;
		return keyValues.ExtractStringField(propertyName, safeExtract);
	}

	protected override bool GetBooleanValue(object source, string propertyName, bool defaultValue)
	{
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.KeyValue[] keyValues = (Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.KeyValue[])source;
		if (!keyValues.TryExtractBooleanField(propertyName, out var value))
		{
			return defaultValue;
		}
		return value;
	}

	protected override long GetLongValue(object source, string propertyName)
	{
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.KeyValue[] keyValues = (Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.KeyValue[])source;
		return keyValues.ExtractLongField(propertyName);
	}

	protected override DateTime GetDateTimeValue(object source, string propertyName)
	{
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.KeyValue[] keyValues = (Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.KeyValue[])source;
		return keyValues.ExtractDateTimeField(propertyName);
	}

	protected override bool SafeGetObjectValue(object source, string propertyName, out object value, StringComparison propertyComparison = StringComparison.InvariantCulture)
	{
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.KeyValue[] keyValues = (Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.KeyValue[])source;
		return keyValues.TryExtractObjectField(propertyName, out value, propertyComparison);
	}

	protected override string GetProfileImageUrl(string email, string sharePointProfileImageUrl)
	{
		bool exoProfileImagesOverride = base.ApiContext.ExoProfileImagesOverride;
		string buffer = string.Format(CultureInfo.InvariantCulture, "{0}|{1}", new object[2]
		{
			exoProfileImagesOverride ? "exo" : "spo",
			exoProfileImagesOverride ? email : sharePointProfileImageUrl
		});
		return string.Format(CultureInfo.InvariantCulture, "{0}/people/profileimage?token={1}", new object[2]
		{
			base.ApiContext.ApiRootUrl,
			WebUtility.UrlEncode(Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.CompressAndBase64EncodeString(buffer))
		});
	}
}
