using System.IO;

namespace Microsoft.SharePoint.Client.Mime;

internal class MimePart
{
	public string ContentId { get; set; }

	public string ContentType { get; set; }

	public ContentTransferEncoding ContentTransferEncoding { get; set; }

	public Stream Stream { get; set; }
}
