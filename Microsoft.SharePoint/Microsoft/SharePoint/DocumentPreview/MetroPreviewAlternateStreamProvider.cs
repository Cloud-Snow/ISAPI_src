using System;
using System.Collections.Generic;
using System.IO;
using System.Web;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.DocumentPreview;

internal class MetroPreviewAlternateStreamProvider : ISPFileAlternateStreamProvider
{
	private const string ULSPrefix = "MetroPreviewAlternateStreamProvider::";

	private readonly IRemotePreviewService service;

	private readonly HttpContext httpContext;

	public static readonly byte Version = 3;

	public MetroPreviewAlternateStreamProvider()
	{
		service = new MonitoredWrapperPreviewService(new WACPreviewService());
		httpContext = HttpContext.Current;
	}

	internal static PreviewGenerationAlgorithm GetAlgorithm(string filename)
	{
		if (filename == null)
		{
			throw new ArgumentNullException("filename");
		}
		string text = Path.GetExtension(filename).TrimStart('.');
		switch (text.ToUpperInvariant())
		{
		case "PPTX":
		case "PPTM":
		case "POTM":
		case "POTX":
		case "PPSM":
		case "PPSX":
			return PreviewGenerationAlgorithm.PGA_Powerpoint;
		case "DOCX":
		case "DOCM":
		case "DOTM":
		case "DOTX":
			return PreviewGenerationAlgorithm.PGA_Word;
		default:
			return PreviewGenerationAlgorithm.PGA_Unknown;
		}
	}

	public void GenerateStream(ISPFileAlternateStreamSource source, uint streamIndex, bool force, SPFileAlternateStreamReader alternateStreamReader, SPFileAlternateStreamWriter alternateStreamWriter)
	{
		ULS.SendTraceTag(5248858u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Verbose, "{0} GetStream", "MetroPreviewAlternateStreamProvider::");
		PreviewImageResolution resolutionFromStreamIndex = PreviewStreamConstants.GetResolutionFromStreamIndex(streamIndex);
		if (PreviewStreamConstants.GetImageIndexFromStreamIndex(streamIndex) != 0)
		{
			throw new NotSupportedException();
		}
		PreviewGenerationAlgorithm algorithm = GetAlgorithm(source.ServerRelativeUrl);
		if (algorithm == PreviewGenerationAlgorithm.PGA_Unknown)
		{
			throw new NotSupportedException();
		}
		if (resolutionFromStreamIndex != PreviewImageResolution.Original)
		{
			PreviewGenerationUtils.GeneratePreviewFromHighResolutionPreview(source, streamIndex, force, alternateStreamReader, alternateStreamWriter, this);
			return;
		}
		string eTag;
		string contentTag;
		Stream stream;
		string previewMetadataPropertyValue;
		using (Stream contentStream = PreviewGenerationUtils.OpenBinaryStream(source, out eTag, out contentTag))
		{
			stream = MetroPreviewImageExtractor.ExtractDocumentPreviewFromStream(contentStream, algorithm, out previewMetadataPropertyValue);
		}
		if (stream != null)
		{
			ULS.SendTraceTag(4544014u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Verbose, "MetroPreviewAlternateStreamProvider::Produced preview stream of {0} bytes", stream.Length);
		}
		else
		{
			if (httpContext == null)
			{
				throw new InvalidOperationException("httpContext is null. Cannot get preview.");
			}
			stream = PreviewGenerationUtils.QueryRemotePreviewService(service, httpContext, source, false, false, out previewMetadataPropertyValue);
		}
		if (stream == null)
		{
			ULS.SendTraceTag(5248859u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "MetroPreviewAlternateStreamProvider::Failed to retrieve a stream, bailing out");
			throw new InvalidOperationException();
		}
		stream.Position = 0L;
		Dictionary<object, object> propChanges = SPDocumentPreviewData.CreatePreviewMetadataProperties(1, new KeyValuePair<int, string>(0, null));
		using (stream)
		{
			alternateStreamWriter(streamIndex, stream, propChanges, contentTag);
		}
	}
}
