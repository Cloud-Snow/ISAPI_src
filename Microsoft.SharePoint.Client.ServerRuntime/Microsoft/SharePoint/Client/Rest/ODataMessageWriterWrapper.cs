using System;
using System.Linq;
using Microsoft.Data.OData;

namespace Microsoft.SharePoint.Client.Rest;

internal class ODataMessageWriterWrapper : RESTfulODataMessageWriter
{
	private ODataMessageWriter m_writer;

	private ProxyContext m_proxyContext;

	public ODataMessageWriterWrapper(ODataMessageWriter writer, ProxyContext proxyContext)
	{
		if (writer == null)
		{
			throw new ArgumentNullException("writer");
		}
		if (proxyContext == null)
		{
			throw new ArgumentNullException("proxyContext");
		}
		m_writer = writer;
		m_proxyContext = proxyContext;
	}

	internal override void WriteServiceDocument(RESTfulODataServiceDocument serviceDocument)
	{
		if (serviceDocument == null)
		{
			throw new ArgumentNullException("serviceDocument");
		}
		ODataWorkspace oDataWorkspace = new ODataWorkspace();
		if (serviceDocument.EntitySets != null)
		{
			oDataWorkspace.Collections = serviceDocument.EntitySets.Select((RESTfulODataResourceInfo feed) => new ODataResourceCollectionInfo
			{
				Name = feed.Name,
				Url = feed.Url
			});
		}
		m_writer.WriteServiceDocument(oDataWorkspace);
	}
}
