using System;
using System.Collections;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.UserProfiles;

internal static class UserProfilePhotos
{
	private static int largeThumbnailSize = 300;

	private static int mediumThumbnailSize = 72;

	private static int smallThumbnailSize = 48;

	public static int LargeThumbnailSize => largeThumbnailSize;

	public static int MediumThumbnailSize => mediumThumbnailSize;

	public static int SmallThumbnailSize => smallThumbnailSize;

	internal static SPFile CreateThumbnail(Bitmap original, int idealWidth, int idealHeight, SPFolder folder, string fileName, Func<Stream, Stream> transform = null)
	{
		return CreateThumbnail(original, idealWidth, idealHeight, folder, fileName, null, transform);
	}

	internal static SPFile CreateThumbnail(Bitmap original, int idealWidth, int idealHeight, SPFolder folder, string fileName, Hashtable properties, Func<Stream, Stream> transform = null)
	{
		int width = original.Width;
		int height = original.Height;
		checked
		{
			if (width > 0 && height > 0)
			{
				int num = 0;
				int num2 = 0;
				int y = 0;
				int x = 0;
				double num3 = 0.35;
				double num4 = 0.5;
				if ((idealWidth == LargeThumbnailSize && idealHeight == LargeThumbnailSize && width < idealWidth && height < idealHeight) || (width == idealWidth && height == idealHeight))
				{
					idealWidth = (num = width);
					idealHeight = (num2 = height);
					y = (x = 0);
				}
				else if (idealWidth == LargeThumbnailSize && idealHeight == LargeThumbnailSize)
				{
					double num5 = (double)width / (double)height;
					double num6 = (double)idealWidth / (double)idealHeight;
					if (num5 < num6)
					{
						idealWidth = (int)Math.Round((double)idealWidth * num5);
					}
					else
					{
						idealHeight = (int)Math.Round((double)idealHeight / num5);
					}
					y = (x = 0);
					num = width;
					num2 = height;
				}
				else if (width < height)
				{
					y = (int)((double)(height - width) * num3);
					num2 = width;
					num = width;
				}
				else
				{
					x = (int)((double)(width - height) * num4);
					num2 = height;
					num = height;
				}
				SPFile result = null;
				using (Bitmap bitmap = new Bitmap(idealWidth, idealHeight, PixelFormat.Format32bppArgb))
				{
					using Graphics graphics = Graphics.FromImage(bitmap);
					Rectangle destRect = new Rectangle(0, 0, idealWidth, idealHeight);
					Rectangle srcRect = new Rectangle(x, y, num, num2);
					graphics.CompositingMode = CompositingMode.SourceCopy;
					graphics.CompositingQuality = CompositingQuality.HighQuality;
					graphics.InterpolationMode = InterpolationMode.HighQualityBicubic;
					graphics.DrawImage(original, destRect, srcRect, GraphicsUnit.Pixel);
					using Stream stream = new MemoryStream();
					if (transform == null)
					{
						bitmap.Save(stream, ImageFormat.Jpeg);
					}
					else
					{
						using Stream stream2 = transform(new Microsoft.Office.Server.Microfeed.NoCloseStream(stream));
						bitmap.Save(stream2, ImageFormat.Jpeg);
					}
					stream.Position = 0L;
					result = ((properties == null) ? folder.Files.Add(fileName, stream, overwrite: true) : folder.Files.Add(fileName, stream, properties, overwrite: true));
				}
				return result;
			}
			return null;
		}
	}
}
