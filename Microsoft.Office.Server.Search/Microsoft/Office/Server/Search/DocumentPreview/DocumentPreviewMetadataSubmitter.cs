using System;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Runtime.Serialization;
using System.Threading;
using Microsoft.Ceres.External.ContentApi;
using Microsoft.Ceres.External.ContentApi.DocumentFeeder;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.DocumentPreview;

namespace Microsoft.Office.Server.Search.DocumentPreview;

internal sealed class DocumentPreviewMetadataSubmitter
{
	[DataContract]
	private class PreviewImageMetadataJson
	{
		[DataMember]
		public readonly int w;

		[DataMember]
		public readonly int h;

		[DataMember]
		public readonly int src;

		public PreviewImageMetadataJson(int width, int height, int source)
		{
			w = width;
			h = height;
			src = source;
		}
	}

	[DataContract]
	private class PreviewImageListJson
	{
		[DataMember]
		public readonly PreviewImageMetadataJson[] previews;

		[DataMember]
		public readonly string token;

		public PreviewImageListJson(string token, PreviewImageMetadataJson[] previews)
		{
			this.previews = previews;
			this.token = token;
		}
	}

	private sealed class CTSDocumentFeeder : Microsoft.Office.Server.Search.DocumentPreview.IDocumentFeeder, IDisposable
	{
		private readonly DocumentFeeder documentFeeder;

		public event EventHandler<Microsoft.Office.Server.Search.DocumentPreview.DocumentFeederEventArgs> DocumentCompleted;

		public event EventHandler<Microsoft.Office.Server.Search.DocumentPreview.DocumentFeederEventArgs> DocumentFailed;

		public CTSDocumentFeeder(DocumentFeeder documentFeeder)
		{
			this.documentFeeder = documentFeeder;
			this.documentFeeder.CompletedCallbackHandlers += OnDocumentCompleted;
			this.documentFeeder.FailedCallbackHandlers += OnDocumentFailed;
		}

		public void Dispose()
		{
			documentFeeder.CompletedCallbackHandlers -= OnDocumentCompleted;
			documentFeeder.FailedCallbackHandlers -= OnDocumentFailed;
			documentFeeder.Dispose();
		}

		public void SubmitDocument(Document document)
		{
			documentFeeder.SubmitDocument(document);
		}

		private void OnDocumentFailed(object sender, DocumentCallback e)
		{
			if (this.DocumentFailed != null)
			{
				this.DocumentFailed(this, new Microsoft.Office.Server.Search.DocumentPreview.DocumentFeederEventArgs(e.DocumentID, e.Messages));
			}
		}

		private void OnDocumentCompleted(object sender, DocumentCallback e)
		{
			if (this.DocumentCompleted != null)
			{
				this.DocumentCompleted(this, new Microsoft.Office.Server.Search.DocumentPreview.DocumentFeederEventArgs(e.DocumentID, e.Messages));
			}
		}
	}

	private const string ULSPrefix = "DocumentPreviewMetadataSubmitter::";

	private const string ManagedProperty_DocId = "DocId";

	private const string ManagedProperty_UniqueId = "UniqueId";

	private const string KeywordQueryClientType = "DocVizUrlMapping";

	internal const int NumFailuresBeforeRecreateDocumentFeeder = 25;

	internal const int NumMaxAllowedOutstandingSubmissions = 100;

	private readonly Func<SearchServiceApplication, Microsoft.Office.Server.Search.DocumentPreview.IDocumentFeeder> feederConstructor;

	private Microsoft.Office.Server.Search.DocumentPreview.IDocumentFeeder documentFeeder;

	private int numConsequtiveFailedSubmissions;

	private int numOutstandingSubmissions;

	private static readonly Lazy<Microsoft.Office.Server.Search.DocumentPreview.DocumentPreviewMetadataSubmitter> Instance = new Lazy<Microsoft.Office.Server.Search.DocumentPreview.DocumentPreviewMetadataSubmitter>(() => new Microsoft.Office.Server.Search.DocumentPreview.DocumentPreviewMetadataSubmitter(GetCTSDocumentFeeder));

	internal static Microsoft.Office.Server.Search.DocumentPreview.IDocumentFeeder GetCTSDocumentFeeder(SearchServiceApplication ssa)
	{
		string[] cssNodeList = (from uri in ssa.GetCtsEndpointAddresses()
			select uri.AbsoluteUri).ToArray();
		DocumentFeederOptions documentFeederOptions = new DocumentFeederOptions();
		documentFeederOptions.CssNodeList = cssNodeList;
		documentFeederOptions.Name = "DocumentPreviewMetadataFeeder";
		documentFeederOptions.Flow = "Microsoft.DocumentPreviewMetadataFeederFlow";
		documentFeederOptions.StandAlone = false;
		documentFeederOptions.NumberOfSessions = 1;
		DocumentFeeder documentFeeder = new DocumentFeeder(documentFeederOptions);
		documentFeeder.MaxRetries = 3;
		documentFeeder.MaxConnectRetries = 3;
		return new CTSDocumentFeeder(documentFeeder);
	}

	private void EnsureDocumentFeeder(SearchServiceApplication ssa)
	{
		lock (this)
		{
			if (documentFeeder == null)
			{
				ULS.SendTraceTag(4796418u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "DocumentPreviewMetadataSubmitter::No DocumentFeeder when submitting a document, will try to create one");
			}
			else
			{
				if (Interlocked.CompareExchange(ref numConsequtiveFailedSubmissions, 0, 25) != 25)
				{
					return;
				}
				ULS.SendTraceTag(4796419u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "DocumentPreviewMetadataSubmitter::Reached the max number of submission failures, re-creating the DocumentFeeder");
			}
			if (documentFeeder != null)
			{
				ULS.SendTraceTag(4796420u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "DocumentPreviewMetadataSubmitter::Disposing the previous DocumentFeeder");
				documentFeeder.DocumentCompleted -= DocumentFeederOnCompletedCallbackHandler;
				documentFeeder.DocumentFailed -= DocumentFeederOnFailedCallbackHandler;
				documentFeeder.Dispose();
				documentFeeder = null;
			}
			Interlocked.Exchange(ref numOutstandingSubmissions, 0);
			try
			{
				documentFeeder = feederConstructor(ssa);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(4796421u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "DocumentPreviewMetadataSubmitter::Failed to create a document feeder:{0}", ex);
			}
			if (documentFeeder != null)
			{
				documentFeeder.DocumentCompleted += DocumentFeederOnCompletedCallbackHandler;
				documentFeeder.DocumentFailed += DocumentFeederOnFailedCallbackHandler;
			}
		}
	}

	private void DocumentFeederOnFailedCallbackHandler(object sender, Microsoft.Office.Server.Search.DocumentPreview.DocumentFeederEventArgs documentFeederEventArgs)
	{
		int num = Interlocked.Increment(ref numConsequtiveFailedSubmissions);
		int num2 = Interlocked.Decrement(ref numOutstandingSubmissions);
		ULS.SendTraceTag(4796422u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "DocumentPreviewMetadataSubmitter::Document failed callback, docId: {0}, failed: {1}, outstanding:{2}, details: {3}", documentFeederEventArgs.DocumentID, num, num2, documentFeederEventArgs.Messages.Aggregate("", (string s, Message message) => s + "\n" + message));
	}

	private void DocumentFeederOnCompletedCallbackHandler(object sender, Microsoft.Office.Server.Search.DocumentPreview.DocumentFeederEventArgs documentFeederEventArgs)
	{
		int num = Interlocked.Exchange(ref numConsequtiveFailedSubmissions, 0);
		int num2 = Interlocked.Decrement(ref numOutstandingSubmissions);
		ULS.SendTraceTag(4796423u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "DocumentPreviewMetadataSubmitter::Document completed callback, docId: {0}, failed: {1}, outstanding:{2}", documentFeederEventArgs.DocumentID, num, num2);
	}

	internal static bool ValidateSearchDocIdAgainstDocumentId(SearchServiceApplication ssa, Guid tenantId, Guid documentId, long searchDocumentId)
	{
		KeywordQueryProperties keywordQueryProperties = new KeywordQueryProperties();
		keywordQueryProperties.SelectProperties.AddRange(new string[2] { "DocId", "UniqueId" });
		keywordQueryProperties.QueryText = "indexdocid=" + searchDocumentId;
		keywordQueryProperties.ClientType = "DocVizUrlMapping";
		keywordQueryProperties.MaxKeywordQueryTextLength = ssa.MaxKeywordQueryTextLength;
		keywordQueryProperties.PartitionId = tenantId;
		keywordQueryProperties.CorrelationId = ULS.CorrelationGet();
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose))
		{
			ULS.SendTraceTag(5285842u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "DocumentPreviewMetadataSubmitter::ValidateSearchDocIdAgainstDocumentId, running a keyword query:<name>{0}</name>", keywordQueryProperties.QueryText);
		}
		ResultTableCollection resultTableCollection = ssa.Execute(keywordQueryProperties);
		resultTableCollection.EnsureDeserialized();
		if (!resultTableCollection.Exists(ResultType.RelevantResults))
		{
			ULS.SendTraceTag(5285843u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "DocumentPreviewMetadataSubmitter::ValidateSearchDocIdAgainstDocumentId, query returned no relevant results");
			return false;
		}
		ResultTable resultTable = resultTableCollection[ResultType.RelevantResults];
		int count = resultTable.ResultRows.Count;
		if (count == 0)
		{
			ULS.SendTraceTag(5285844u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "DocumentPreviewMetadataSubmitter::ValidateSearchDocIdAgainstDocumentId, Found no documents by docId {0}", searchDocumentId);
			return false;
		}
		if (count > 1)
		{
			ULS.SendTraceTag(5285845u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "DocumentPreviewMetadataSubmitter::ValidateSearchDocIdAgainstDocumentId, Found multiple ({1}) documents by docId {0}", searchDocumentId, count);
			return false;
		}
		foreach (DataRow resultRow in resultTable.ResultRows)
		{
			string text = resultRow["UniqueId"] as string;
			object obj = resultRow["DocId"];
			if (text == null || obj == null || !(obj is long num))
			{
				ULS.SendTraceTag(5285846u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "DocumentPreviewMetadataSubmitter::ValidateSearchDocIdAgainstDocumentId, Unexpected types of columns. Values: uniqueid:{0}, docid:{1}", text, obj);
				continue;
			}
			ULS.SendTraceTag(5285847u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "DocumentPreviewMetadataSubmitter::ValidateSearchDocIdAgainstDocumentId, Crawled uniqueid: {0}, id: {1}", text, searchDocumentId);
			if (num != searchDocumentId)
			{
				ULS.SendTraceTag(5285848u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "DocumentPreviewMetadataSubmitter::ValidateSearchDocIdAgainstDocumentId, Doc IDs in query and result don't match. Query:{0}, result:{1}", searchDocumentId, num);
				return false;
			}
			Guid guid;
			try
			{
				guid = new Guid(text);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(5285849u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "DocumentPreviewMetadataSubmitter::ValidateSearchDocIdAgainstDocumentId, Failed to create GUID from '{0}'. Exception: {1}", text, ex);
				return false;
			}
			ULS.SendTraceTag(5285850u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "DocumentPreviewMetadataSubmitter::ValidateSearchDocIdAgainstDocumentId, Comparing GUIDs. Original:{0}, query result:{1}", documentId, guid);
			return documentId == guid;
		}
		return false;
	}

	private static string GetJson(PreviewMetadataInfo previewImageMetadataInfo)
	{
		PreviewImageListJson data = new PreviewImageListJson(previewImageMetadataInfo.MetadataToken, previewImageMetadataInfo.PreviewImages.Select((PreviewImageMetadataInfo p) => new PreviewImageMetadataJson(p.PreviewImageWidth, p.PreviewImageHeight, (int)p.PreviewImageSource)).ToArray());
		return data.ToJson();
	}

	private void SubmitDocument(SearchServiceApplication ssa, Guid tenantId, long docId, PreviewMetadataInfo previewImageMetadataInfo)
	{
		ULS.SendTraceTag(4796424u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "DocumentPreviewMetadataSubmitter::Submitting document, id:{0}, tenantId:{1}", docId, tenantId);
		int num = numOutstandingSubmissions;
		if (num > 100)
		{
			ULS.SendTraceTag(5903705u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "DocumentPreviewMetadataSubmitter::NOT submitting document, bailing out because the max number of outstanding submissions is reached: {0}", num);
			return;
		}
		Document document = new Document(Convert.ToString(docId, CultureInfo.InvariantCulture), Operation.Update);
		string json = GetJson(previewImageMetadataInfo);
		ULS.SendTraceTag(4796425u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "DocumentPreviewMetadataSubmitter::JSON data for preview:{0}", json);
		document.SetString("DocumentPreviewMetadata", json);
		document.SetGuid("tenantId", tenantId);
		document.SetLong("externalId", docId);
		lock (this)
		{
			EnsureDocumentFeeder(ssa);
			if (documentFeeder != null)
			{
				documentFeeder.SubmitDocument(document);
				Interlocked.Increment(ref numOutstandingSubmissions);
				ULS.SendTraceTag(5903706u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "DocumentPreviewMetadataSubmitter::Submitted document, id:{0}, tenantId:{1}, oustanding:{2}", docId, tenantId, numOutstandingSubmissions);
			}
			else
			{
				ULS.SendTraceTag(4796426u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "DocumentPreviewMetadataSubmitter::No feeder, ignoring the document, json data:{0}", json);
			}
		}
	}

	internal static Microsoft.Office.Server.Search.DocumentPreview.DocumentPreviewMetadataSubmitter GetInstance()
	{
		return Instance.Value;
	}

	public static void SubmitDocumentPreviewMetadata(SearchServiceApplication ssa, Guid documentId, Guid tenantId, long searchDocumentId, PreviewMetadataInfo previewMetadataInfo)
	{
		if (!ValidateSearchDocIdAgainstDocumentId(ssa, tenantId, documentId, searchDocumentId))
		{
			ULS.SendTraceTag(5285851u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "DocumentPreviewMetadataSubmitter::Validation of docId against the GUID failed. docId:{0}, uniqueId:{1}", searchDocumentId, documentId);
		}
		else
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				GetInstance().SubmitDocument(ssa, tenantId, searchDocumentId, previewMetadataInfo);
			});
		}
	}

	internal DocumentPreviewMetadataSubmitter(Func<SearchServiceApplication, Microsoft.Office.Server.Search.DocumentPreview.IDocumentFeeder> feederConstructor)
	{
		ULS.SendTraceTag(5903707u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "DocumentPreviewMetadataSubmitter::DocumentPreviewMetadataSubmitter constructor, id:{0}", Guid.NewGuid());
		if (feederConstructor == null)
		{
			throw new ArgumentNullException("feederConstructor");
		}
		this.feederConstructor = feederConstructor;
	}
}
