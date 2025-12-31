namespace Microsoft.Office.Server.Search.Internal.Protocols.SharePoint2006;

internal static class SiteDataManager
{
	internal static Microsoft.Office.Server.Search.Internal.Protocols.SharePoint2006.SiteDataImpl CreateSiteData(Microsoft.Office.Server.Search.Internal.Protocols.SharePoint2006.WssVersions protocolVersion, Microsoft.Office.Server.Search.Internal.Protocols.CProtocolHelper protocolHelper)
	{
		return protocolVersion switch
		{
			Microsoft.Office.Server.Search.Internal.Protocols.SharePoint2006.WssVersions.STS_VERSION_V4 => new Microsoft.Office.Server.Search.Internal.Protocols.SharePoint2006.SiteDataImplForSTS_VERSION_V4(protocolHelper), 
			Microsoft.Office.Server.Search.Internal.Protocols.SharePoint2006.WssVersions.STS_VERSION_V5 => new Microsoft.Office.Server.Search.Internal.Protocols.SharePoint2006.SiteDataImplForSTS_VERSION_V5(protocolHelper), 
			_ => new Microsoft.Office.Server.Search.Internal.Protocols.SharePoint2006.SiteDataImpl(protocolHelper), 
		};
	}
}
