using System;
using Microsoft.Data.OData;

namespace Microsoft.SharePoint.Client.Rest;

internal class ODataSerializer : RESTfulODataSerializer
{
	internal override void Write(object value, ServerStub serverStub, Uri path, RESTfulODataWriter writer, RESTfulQuery query, ProxyContext proxyContext)
	{
		ODataSerializeUtility.Write(value, serverStub, path, (ODataWriter)writer.UnderlyingODataWriter, query, proxyContext);
	}
}
