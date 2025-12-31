using System;
using System.IO;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.DocumentPreview;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.EmailDigest;

internal class DocumentPreviewSource : Microsoft.Office.Server.Search.EmailDigest.IDocumentPreviewSource
{
	private const string ULSPrefix = "DocumentPreviewSource::";

	private const string DocumentPreviewPartitionId = "74508fd7-9820-49b3-9c40-d4047c957104";

	public Microsoft.Office.Server.Search.EmailDigest.DocumentPreview GetDocumentPreview(Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument document)
	{
		try
		{
			using (new SPMonitoredScope("DocumentPreviewSource::GetDocumentPreview", TraceSeverity.Medium))
			{
				using SPSite sPSite = new SPSite(document.Path);
				using SPWeb sPWeb = sPSite.OpenWeb();
				SPFile file = sPWeb.GetFile(document.Path);
				using Stream stream = file.OpenAlternateStream("74508fd7-9820-49b3-9c40-d4047c957104");
				if (stream != null && stream.Length > 0)
				{
					string mimeType;
					int height;
					int width;
					PreviewImageSource source;
					Stream stream2 = SPDocumentPreviewData.ParseDocumentPreviewStream(stream, out mimeType, out height, out width, out source);
					ULS.SendTraceTag(7644062u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "DocumentPreviewSource::image stream length:{0}", stream2.Length);
					Guid guid = Guid.NewGuid();
					Microsoft.Office.Server.Search.EmailDigest.DocumentPreview documentPreview = new Microsoft.Office.Server.Search.EmailDigest.DocumentPreview();
					documentPreview.Data = stream2;
					documentPreview.Id = guid;
					documentPreview.MimeType = mimeType;
					documentPreview.Link = "cid:" + guid;
					Microsoft.Office.Server.Search.EmailDigest.DocumentPreview documentPreview2 = documentPreview;
					ULS.SendTraceTag(7644063u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "DocumentPreviewSource::set document preview data of length:{0}", documentPreview2.Data.Length);
					return documentPreview2;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7644064u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "DocumentPreviewSource::AlternateStream Exception: {0}. {1}", ex.Message, ex);
		}
		return null;
	}
}
