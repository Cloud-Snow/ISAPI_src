namespace Microsoft.SharePoint.Client.Mime;

internal enum MimeWriterState
{
	Start,
	StartPreface,
	StartPart,
	Header,
	Content,
	Closed
}
