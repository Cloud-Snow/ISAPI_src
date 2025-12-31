using System;

namespace Microsoft.Office.Server.Search.WebControls;

internal class SrhdcNoInternalUrlException : Microsoft.Office.Server.Search.WebControls.SrhdcException
{
	public SrhdcNoInternalUrlException(Exception innerException)
		: base(innerException.Message, innerException, 0)
	{
	}
}
