using System.Collections.Generic;
using Microsoft.SharePoint.Administration;

namespace Microsoft.SharePoint.Marketplace.CorporateCuratedGallery;

internal interface ISPCorporateCatalogAccessor
{
	List<InternalAppStateInfo> GetAppStates(ref string pagingInfo);
}
