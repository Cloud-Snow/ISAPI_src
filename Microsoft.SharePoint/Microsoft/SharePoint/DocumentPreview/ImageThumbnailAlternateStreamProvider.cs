using System;
using System.Collections.Generic;
using System.IO;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.DocumentPreview;

internal class ImageThumbnailAlternateStreamProvider : ISPFileAlternateStreamProvider
{
	private const int MaxAllowedImageStreamLength = 52428800;

	private const string ULSPrefix = "ImageThumbnailAlternateStreamProvider::";

	public static readonly byte Version = 2;

	public void GenerateStream(ISPFileAlternateStreamSource source, uint streamIndex, bool force, SPFileAlternateStreamReader alternateStreamReader, SPFileAlternateStreamWriter alternateStreamWriter)
	{
		PreviewImageResolution resolutionFromStreamIndex = PreviewStreamConstants.GetResolutionFromStreamIndex(streamIndex);
		if (PreviewStreamConstants.GetImageIndexFromStreamIndex(streamIndex) != 0)
		{
			throw new NotSupportedException();
		}
		SPChunkedStream sPChunkedStream = null;
		try
		{
			if (resolutionFromStreamIndex != PreviewImageResolution.Original)
			{
				PreviewGenerationUtils.GeneratePreviewFromHighResolutionPreview(source, streamIndex, force, alternateStreamReader, alternateStreamWriter, this);
				return;
			}
			string eTag;
			string contentTag;
			using (Stream stream = PreviewGenerationUtils.OpenBinaryStream(source, out eTag, out contentTag))
			{
				if (stream.Length > 52428800)
				{
					ULS.SendTraceTag(6354051u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "{0}Image stream length {1} exceeds the maximum allowed length {2}", "ImageThumbnailAlternateStreamProvider::", stream.Length, 52428800);
					return;
				}
				sPChunkedStream = new SPChunkedStream((int)stream.Length);
				stream.CopyTo(sPChunkedStream);
				sPChunkedStream.Position = 0L;
			}
			PreviewImage previewImage = ImageExtractionUtil.GetPreviewImage(sPChunkedStream, PreviewImageConstraint.None, PreviewImageResolution.Original, shouldExtractImageMetadata: true, cropImage: false);
			using (previewImage.PreviewImageStream)
			{
				string mimeType = PreviewGenerationUtils.GetMimeType(previewImage.PreviewImageFormat);
				string previewMetadataPropertyValue;
				using Stream data = SPDocumentPreviewData.CreateDocumentPreviewStream(previewImage.PreviewImageStream, mimeType, previewImage.PreviewImageSize.Height, previewImage.PreviewImageSize.Width, PreviewImageSource.ImageSourceExtraction, out previewMetadataPropertyValue);
				Dictionary<object, object> dictionary = SPDocumentPreviewData.CreatePreviewMetadataProperties(1, new KeyValuePair<int, string>(0, null));
				AppendImageMetadata(previewImage.SourceImageProperties, dictionary);
				alternateStreamWriter(streamIndex, data, dictionary, contentTag);
			}
		}
		finally
		{
			sPChunkedStream?.Dispose();
		}
	}

	private static void AppendImageMetadata(ImageProperties from, Dictionary<object, object> to)
	{
		if (to == null)
		{
			throw new ArgumentNullException("to");
		}
		if (from.DatePictureTaken != DateTime.MinValue)
		{
			to["vti_exif_DatePictureTaken"] = from.DatePictureTaken;
		}
	}
}
