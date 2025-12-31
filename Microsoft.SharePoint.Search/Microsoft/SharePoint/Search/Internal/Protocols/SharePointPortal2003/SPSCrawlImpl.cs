using System;
using System.Net;
using Microsoft.SharePoint.Search.Internal.Protocols.SPSCrawl;

namespace Microsoft.SharePoint.Search.Internal.Protocols.SharePointPortal2003;

internal class SPSCrawlImpl : PortalCrawl
{
	private CProtocolHelper m_ProtocolHelper;

	internal SPSCrawlImpl(CProtocolHelper ProtocolHelper)
	{
		m_ProtocolHelper = ProtocolHelper;
		base.Timeout = m_ProtocolHelper.Timeout;
		if (m_ProtocolHelper.UseCertificate())
		{
			base.ClientCertificates.Clear();
			base.ClientCertificates.Add(m_ProtocolHelper.Certificate);
		}
	}

	protected override WebRequest GetWebRequest(Uri uri)
	{
		return m_ProtocolHelper.CreateWebRequest(uri, base.GetWebRequest);
	}

	protected override WebResponse GetWebResponse(WebRequest request)
	{
		WebResponse webResponse = base.GetWebResponse(request);
		m_ProtocolHelper.ProcessResponse(webResponse);
		return webResponse;
	}
}
