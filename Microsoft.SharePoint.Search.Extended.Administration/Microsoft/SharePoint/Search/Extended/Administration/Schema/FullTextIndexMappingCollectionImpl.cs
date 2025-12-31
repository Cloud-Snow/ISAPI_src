using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

internal class FullTextIndexMappingCollectionImpl : ServiceClient<ServiceLocator<SchemaService>, SchemaService>, FullTextIndexMappingCollection, IEnumerable<FullTextIndexMapping>, IEnumerable
{
	private readonly long ManagedPropertyId;

	public FullTextIndexMappingCollectionImpl(long ManagedPropertyId, ServiceLocator<SchemaService> serviceLocator)
		: base(serviceLocator)
	{
		this.ManagedPropertyId = ManagedPropertyId;
	}

	public IEnumerator<FullTextIndexMapping> GetEnumerator()
	{
		List<FullTextIndexMapping> list = new List<FullTextIndexMapping>();
		IList<FullTextIndexMappingDTO> list2 = interceptor.Execute(() => base.Service.GetFullTextIndexMappings(ManagedPropertyId));
		foreach (FullTextIndexMappingDTO item in list2)
		{
			list.Add(new FullTextIndexMappingImpl(item.ManagedPropertyName, item.FullTextIndexName, item.ImportanceLevel, serviceLocator));
		}
		return list.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	public FullTextIndexMapping Create(FullTextIndex fti, int importanceLevel)
	{
		FullTextIndexDTO ftiDto = interceptor.Execute(() => base.Service.GetFullTextIndex(fti.Name));
		FullTextIndexMappingDTO fullTextIndexMappingDTO = interceptor.Execute(() => base.Service.CreateFullTextIndexMapping(ManagedPropertyId, ftiDto.Id, importanceLevel));
		return new FullTextIndexMappingImpl(fullTextIndexMappingDTO.ManagedPropertyName, fullTextIndexMappingDTO.FullTextIndexName, fullTextIndexMappingDTO.ImportanceLevel, serviceLocator);
	}
}
