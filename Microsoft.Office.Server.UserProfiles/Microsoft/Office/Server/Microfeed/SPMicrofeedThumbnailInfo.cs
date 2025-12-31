using System.Drawing;

namespace Microsoft.Office.Server.Microfeed;

internal class SPMicrofeedThumbnailInfo
{
	public Microsoft.Office.Server.Microfeed.SPMicrofeedThumbnailStatus Status { get; private set; }

	public Image OriginalImage { get; private set; }

	public byte[] ThumbnailBytes { get; private set; }

	public Size ThumbnailSize { get; private set; }

	public SPMicrofeedThumbnailInfo(Microsoft.Office.Server.Microfeed.SPMicrofeedThumbnailStatus status, Image originalImage, byte[] thumbnailBytes, Size thumbnailSize)
	{
		Status = status;
		OriginalImage = originalImage;
		ThumbnailBytes = thumbnailBytes;
		ThumbnailSize = thumbnailSize;
	}
}
