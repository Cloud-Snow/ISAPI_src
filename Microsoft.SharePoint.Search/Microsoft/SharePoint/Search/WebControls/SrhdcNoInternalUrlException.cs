using System;

namespace Microsoft.SharePoint.Search.WebControls;

internal class SrhdcNoInternalUrlException : SrhdcException
{
	public SrhdcNoInternalUrlException(Exception innerException)
		: base(innerException.Message, innerException, 0)
	{
	}
}
