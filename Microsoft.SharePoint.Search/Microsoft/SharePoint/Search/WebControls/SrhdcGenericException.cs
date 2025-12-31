using System;

namespace Microsoft.SharePoint.Search.WebControls;

internal class SrhdcGenericException : SrhdcException
{
	public SrhdcGenericException(Exception ex)
		: base(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_GenericError), ex, 0)
	{
	}
}
