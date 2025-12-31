namespace Microsoft.SharePoint.Search.WebControls;

internal class SrhdcNoKeywordException : SrhdcException
{
	public SrhdcNoKeywordException(string message, int hresult)
		: base(message, hresult)
	{
	}
}
