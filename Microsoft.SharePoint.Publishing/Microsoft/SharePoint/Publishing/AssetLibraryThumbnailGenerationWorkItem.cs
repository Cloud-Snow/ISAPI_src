using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Publishing;

internal class AssetLibraryThumbnailGenerationWorkItem : IUpgradeWorkItem
{
	public void PerformUpgrade(SPWeb web, string data)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		SPDocumentLibrary sPDocumentLibrary = (SPDocumentLibrary)web.Lists[new Guid(data)];
		ULS.SendTraceTag(1680958820u, ULSCat.msoulscat_CMS_AssetLibrary, ULSTraceLevel.Medium, "Generating thumbnails for image library {0} on web {1}", sPDocumentLibrary.Title, web.ServerRelativeUrl);
		CacheManagerFactory.GetManager(web.Site);
		AssetLibrary.AccessAllFileStreams(null, sPDocumentLibrary, "portalsuperreader");
		ULS.SendTraceTag(1680958821u, ULSCat.msoulscat_CMS_AssetLibrary, ULSTraceLevel.Verbose, "Generated thumbnails for image library {0} on web {1}", sPDocumentLibrary.Title, web.ServerRelativeUrl);
	}
}
