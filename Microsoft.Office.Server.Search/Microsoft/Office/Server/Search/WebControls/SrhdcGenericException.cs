using System;

namespace Microsoft.Office.Server.Search.WebControls;

internal class SrhdcGenericException : Microsoft.Office.Server.Search.WebControls.SrhdcException
{
	public SrhdcGenericException(Exception ex)
		: base(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_GenericError), ex, 0)
	{
	}
}
