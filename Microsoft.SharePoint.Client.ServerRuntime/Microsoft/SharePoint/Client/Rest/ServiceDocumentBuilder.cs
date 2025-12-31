using System;
using System.Collections.Generic;
using System.Diagnostics;
using Microsoft.Data.OData;

namespace Microsoft.SharePoint.Client.Rest;

internal class ServiceDocumentBuilder
{
	private ODataWorkspace m_serviceDocument;

	internal ODataWorkspace ServiceDocument => m_serviceDocument;

	internal ServiceDocumentBuilder(ProxyContext proxyContext)
	{
		if (proxyContext == null)
		{
			throw new ArgumentNullException("proxyContext");
		}
		IDictionary<string, UrlSegmentAliasInfo> urlSegmentAliasMap = ProxyMap.GetUrlSegmentAliasMap(proxyContext.ServiceHost);
		IEnumerable<EdmModelProvider> enumerable = ProxyMap.CreateEdmModelProviders(proxyContext.ServiceHost);
		ODataWorkspace oDataWorkspace = new ODataWorkspace();
		List<ODataResourceCollectionInfo> list = new List<ODataResourceCollectionInfo>();
		foreach (KeyValuePair<string, UrlSegmentAliasInfo> item in urlSegmentAliasMap)
		{
			string key = item.Key;
			Type resourceType = item.Value.ResourceType;
			if (resourceType == null || item.Value.ExcludedFromServiceDocument)
			{
				proxyContext.ServiceHost.SendTraceTag(6604119u, TraceLevel.Info, "Skip '{0}' in the service document as the ResourceType is unknown or ExcludedFromServiceDocument={1}", key, item.Value.ExcludedFromServiceDocument);
				continue;
			}
			ServerStub serverStub = ProxyMap.GetServerStub(resourceType, proxyContext.ServiceHost);
			if (serverStub != null && serverStub.IsFeed)
			{
				list.Add(new ODataResourceCollectionInfo
				{
					Name = key,
					Url = new Uri(key, UriKind.Relative)
				});
			}
		}
		foreach (EdmModelProvider item2 in enumerable)
		{
			RESTfulODataServiceDocument serviceDocument = item2.GetServiceDocument(proxyContext);
			if (serviceDocument == null || serviceDocument.EntitySets == null)
			{
				continue;
			}
			foreach (RESTfulODataResourceInfo entitySet in serviceDocument.EntitySets)
			{
				list.Add(new ODataResourceCollectionInfo
				{
					Name = entitySet.Name,
					Url = entitySet.Url
				});
			}
		}
		oDataWorkspace.Collections = list;
		m_serviceDocument = oDataWorkspace;
	}
}
