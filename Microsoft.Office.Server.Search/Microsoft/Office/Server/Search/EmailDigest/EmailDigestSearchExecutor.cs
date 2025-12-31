using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text;
using System.Web.Script.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.EmailDigest;

internal class EmailDigestSearchExecutor : Microsoft.Office.Server.Search.EmailDigest.EmailDigestSearchExecutorBase, Microsoft.Office.Server.Search.EmailDigest.IDocumentDataSource
{
	private const string ULSPrefix = "EmailDigestSearchExecutor::";

	private const string PeopleSource = "b09a7990-05ea-4af9-81ef-edfab16c4e31";

	private const string GraphSource = "8413CD39-2156-4E00-B54D-11EFD9ABDB89";

	private const string ListItemContentSource = "STS_ListItem_";

	private const int NumberOfItemsToShow = 6;

	private readonly Dictionary<string, Microsoft.Office.Server.Search.EmailDigest.Person> cachedActorData;

	public EmailDigestSearchExecutor(SearchServiceApplicationProxy proxy, Dictionary<string, Microsoft.Office.Server.Search.EmailDigest.Person> actorData, Guid siteSubscriptionGuid)
		: base(proxy, siteSubscriptionGuid)
	{
		cachedActorData = actorData;
	}

	public List<Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument> GetEmailDigestDocuments()
	{
		using (new SPMonitoredScope("EmailDigestSearchExecutor::GetEmailDigestDocuments", TraceSeverity.Medium))
		{
			using KeywordQuery query = new KeywordQuery(Proxy);
			InitializeEmailDigestDocumentsQuery(query);
			ResultTableCollection resultTableCollection = ExecuteQuery(query);
			return (resultTableCollection != null) ? ParseResults(resultTableCollection) : new List<Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument>();
		}
	}

	public void GetActorDataFromIndex(List<string> actorIds, List<Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument> documents)
	{
		if (!actorIds.Any())
		{
			ULS.SendTraceTag(7644165u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "EmailDigestSearchExecutor::No actor id provided");
			return;
		}
		StringBuilder stringBuilder = new StringBuilder();
		foreach (string item in actorIds.Where((string actorId) => !cachedActorData.ContainsKey(actorId)))
		{
			stringBuilder.Append(" IndexDocId=" + item);
		}
		if (stringBuilder.Length == 0)
		{
			ULS.SendTraceTag(7644166u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestSearchExecutor::All actors already in cache");
			return;
		}
		try
		{
			using KeywordQuery keywordQuery = new KeywordQuery(Proxy);
			InitializeQuery(keywordQuery);
			keywordQuery.ClientType = "EmailDigestPeople";
			keywordQuery.QueryText = stringBuilder.ToString();
			keywordQuery.SelectProperties.AddRange(new string[3] { "WorkEmail", "DocId", "PreferredName" });
			keywordQuery.SourceId = new Guid("b09a7990-05ea-4af9-81ef-edfab16c4e31");
			ResultTableCollection resultTableCollection = ExecuteQuery(keywordQuery);
			if (resultTableCollection == null)
			{
				ULS.SendTraceTag(7644167u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "EmailDigestSearchExecutor::People search returned no results");
				return;
			}
			ResultTable resultTable = resultTableCollection[ResultType.RelevantResults];
			foreach (DataRow resultRow in resultTable.ResultRows)
			{
				ULS.SendTraceTag(7644168u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestSearchExecutor::Found actor name and email");
				if (!resultRow.Table.Columns.Contains("WorkEmail") || !resultRow.Table.Columns.Contains("PreferredName") || !resultRow.Table.Columns.Contains("DocId"))
				{
					ULS.SendTraceTag(7644169u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "EmailDigestSearchExecutor::Missing column from people search result");
					continue;
				}
				string email = resultRow["WorkEmail"] as string;
				string name = resultRow["PreferredName"] as string;
				string text = resultRow["DocId"].ToString();
				if (!string.IsNullOrEmpty(text))
				{
					ULS.SendTraceTag(7644170u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestSearchExecutor::Got actor {0}", text);
					cachedActorData.Add(text, new Microsoft.Office.Server.Search.EmailDigest.Person
					{
						Email = email,
						Name = name
					});
				}
				else
				{
					ULS.SendTraceTag(7644171u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "EmailDigestSearchExecutor::Couldn't get actor");
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7644172u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "EmailDigestSearchExecutor::Couldn't search for actors; exception {0}", ex);
			throw;
		}
		ParseCachedUsers(documents);
	}

	private static void InitializeEmailDigestDocumentsQuery(KeywordQuery query)
	{
		InitializeQuery(query);
		query.QueryText = "(NOT HideFromDelve:True) AND (FileExtension:doc OR FileExtension:docx OR FileExtension:ppt OR FileExtension:pptx OR FileExtension:xls OR FileExtension:xlsx OR FileExtension:pdf)";
		query.Properties["GraphQuery"] = "and(actor(me,action:" + 1021 + "),actor(me,or(action:" + 1021 + ",action:" + 1036 + ",action:" + 1037 + ",action:" + 1039 + ")))";
		query.Properties["GraphRankingModel"] = "action:1021,weight:1,edgeFunc:weight,mergeFunc:max";
		query.Properties["RankingModelId"] = "0c77ded8-c3ef-466d-929d-905670ea1d72";
		query.Properties["CorrelationId"] = ULS.CorrelationGet();
		query.RowLimit = 6;
		query.SelectProperties.AddRange(new string[12]
		{
			"Path", "Title", "LastModifiedTime", "ServerRedirectedUrl", "ViewCountLifetime", "SiteTitle", "authorowsuser", "editorowsuser", "FileExtension", "FileType",
			"Edges", "ContentClass"
		});
		query.SourceId = new Guid("8413CD39-2156-4E00-B54D-11EFD9ABDB89");
		query.ClientType = "EmailDigestInfeed";
	}

	private static void InitializeQuery(KeywordQuery query)
	{
		query.EnableQueryRules = false;
		query.ProcessBestBets = false;
		query.ProcessPersonalFavorites = false;
		query.BypassResultTypes = true;
		query.EnableStemming = false;
	}

	private List<Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument> ParseResults(ResultTableCollection results)
	{
		ResultTable resultTable = results[ResultType.RelevantResults];
		List<Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument> list = new List<Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument>(resultTable.RowCount);
		if (resultTable == null)
		{
			ULS.SendTraceTag(7644173u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "EmailDigestSearchExecutor::RelevantResults table is null");
			return list;
		}
		if (resultTable.RowCount <= 0)
		{
			ULS.SendTraceTag(7644174u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "EmailDigestSearchExecutor::No rows returned by search. RelevantResults table has no rows");
			return list;
		}
		ULS.SendTraceTag(7644175u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestSearchExecutor::Found relevant results table. Row count: {0}", resultTable.RowCount);
		foreach (DataRow resultRow in resultTable.ResultRows)
		{
			string text = resultRow["ContentClass"] as string;
			if (!text.StartsWith("STS_ListItem_"))
			{
				ULS.SendTraceTag(7644176u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "EmailDigestSearchExecutor::Skipping non-document content '{0}'", text);
			}
			string path = resultRow["Path"] as string;
			string serverRedirectedUrl = resultRow["ServerRedirectedUrl"] as string;
			string title = resultRow["Title"] as string;
			string docLocation = resultRow["SiteTitle"] as string;
			object obj = resultRow["ViewCountLifetime"] ?? "0";
			string views = obj.ToString();
			string lastModified = resultRow["LastModifiedTime"] as string;
			string text2 = resultRow["FileExtension"] as string;
			object obj2 = resultRow["DocId"] ?? string.Empty;
			string docId = obj2.ToString();
			Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.ClientName fileClientFromExtension = Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.GetFileClientFromExtension(text2);
			views = Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.GetLocalizedViewText(views);
			title = Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.AddZeroWidthSpaces(title);
			Microsoft.Office.Server.Search.EmailDigest.Person person = new Microsoft.Office.Server.Search.EmailDigest.Person();
			person.Name = string.Empty;
			person.Email = string.Empty;
			Microsoft.Office.Server.Search.EmailDigest.Person author = person;
			try
			{
				author = ParseAuthorProperties(resultRow["authorowsuser"] as string);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7644177u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "EmailDigestSearchExecutor::Exception occured when getting author: {0}", ex);
			}
			ULS.SendTraceTag(7644178u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestSearchExecutor::Selected a document of type '{0}'", text2);
			Microsoft.Office.Server.Search.EmailDigest.EmailDigestEdge emailDigestEdge = null;
			if (resultRow.Table.Columns.Contains("Edges") && !string.IsNullOrEmpty(resultRow["Edges"] as string))
			{
				List<Microsoft.Office.Server.Search.EmailDigest.EmailDigestEdge> source = new JavaScriptSerializer().Deserialize<Microsoft.Office.Server.Search.EmailDigest.EmailDigestEdge[]>(resultRow["Edges"] as string).ToList();
				emailDigestEdge = source.OrderByDescending((Microsoft.Office.Server.Search.EmailDigest.EmailDigestEdge p) => p.Properties.Weight).First();
			}
			else
			{
				ULS.SendTraceTag(7644179u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "EmailDigestSearchExecutor::Search result did not contain Edges");
			}
			Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument emailDigestDocument = new Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument();
			emailDigestDocument.Title = title;
			emailDigestDocument.Author = author;
			emailDigestDocument.Path = path;
			emailDigestDocument.ServerRedirectedUrl = serverRedirectedUrl;
			emailDigestDocument.DocLocation = docLocation;
			emailDigestDocument.EmailDigestEdge = emailDigestEdge;
			emailDigestDocument.DocAction = views;
			emailDigestDocument.DocType = fileClientFromExtension;
			emailDigestDocument.LastModified = lastModified;
			emailDigestDocument.DocId = docId;
			Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument item = emailDigestDocument;
			list.Add(item);
		}
		return list;
	}

	internal Microsoft.Office.Server.Search.EmailDigest.Person ParseAuthorProperties(string authorowsuser)
	{
		Microsoft.Office.Server.Search.EmailDigest.Person person = new Microsoft.Office.Server.Search.EmailDigest.Person();
		if (!string.IsNullOrEmpty(authorowsuser))
		{
			string[] array = authorowsuser.Split('|');
			if (array.Count() > 1)
			{
				person.Name = array[1].Trim();
				person.Email = array[4].Trim();
			}
		}
		return person;
	}

	internal void ParseCachedUsers(List<Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument> documents)
	{
		foreach (Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument item in documents.Where((Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument document) => document.TidbitData != null && !string.IsNullOrEmpty(document.TidbitData.IndexUserId)))
		{
			if (!cachedActorData.ContainsKey(item.TidbitData.IndexUserId))
			{
				ULS.SendTraceTag(7644180u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "EmailDigestSearchExecutor::Failed to get actor id {0}", item.TidbitData.IndexUserId);
			}
			else
			{
				item.TidbitData.Person = cachedActorData[item.TidbitData.IndexUserId];
			}
		}
	}
}
