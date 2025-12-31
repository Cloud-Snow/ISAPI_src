namespace Microsoft.SharePoint.Search.Administration;

internal abstract class FileCopyProgressIndicator
{
	internal abstract ulong Processed { set; }

	internal FileCopyProgressIndicator()
	{
	}
}
