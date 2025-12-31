using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using Microsoft.Data.Edm;
using Microsoft.Data.OData;

namespace Microsoft.SharePoint.Client.Rest;

internal abstract class RestRequestProcessorBase : RESTfulRequestProcessor, IDisposable
{
	private AggregatedEdmModel m_edmModel;

	public RestRequestProcessorBase(ClientServiceHost serviceHost, ProxyContext proxyContext)
		: base(serviceHost, proxyContext)
	{
		base.ProxyContext.ODataSerializer = new ODataSerializer();
	}

	protected IEdmModel GetEdmModel(object target)
	{
		if (m_edmModel != null)
		{
			if (m_edmModel.Target != target)
			{
				base.ServiceHost.SendTraceTag(5890590u, TraceLevel.Warning, "The old EdmModel target {0} is differnt than the new one {1}", m_edmModel.Target, target);
				m_edmModel = new AggregatedEdmModel(base.ProxyContext, EdmModelUsage.Default, target);
			}
		}
		else
		{
			m_edmModel = new AggregatedEdmModel(base.ProxyContext, EdmModelUsage.Default, target);
		}
		return m_edmModel;
	}

	protected ODataMessageReader CreateODataMessageReader(Stream inputStream, IDictionary<string, string> headers, string httpMethod, object target = null)
	{
		int maxParseMessageSizeOrDefault = base.ServiceHost.ClientRequestServiceSettings.MaxParseMessageSizeOrDefault;
		RestRequestMessage requestMessage = new RestRequestMessage(new MaxSizeRequestStream(inputStream, maxParseMessageSizeOrDefault), headers, httpMethod);
		ODataMessageReaderSettings oDataMessageReaderSettings = new ODataMessageReaderSettings();
		oDataMessageReaderSettings.BaseUri = base.ServiceHost.ServiceBaseUriWithPathPartition;
		oDataMessageReaderSettings.CheckCharacters = true;
		oDataMessageReaderSettings.DisablePrimitiveTypeConversion = false;
		oDataMessageReaderSettings.ShouldIncludeAnnotation = (string x) => true;
		ODataMessageReaderSettings settings = oDataMessageReaderSettings;
		return new ODataMessageReader(requestMessage, settings, GetEdmModel(target));
	}
}
