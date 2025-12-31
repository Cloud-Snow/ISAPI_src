namespace Microsoft.Office.Server.Search.WebControls;

internal class SrhdcNoKeywordException : Microsoft.Office.Server.Search.WebControls.SrhdcException
{
	public SrhdcNoKeywordException(string message, int hresult)
		: base(message, hresult)
	{
	}
}
