using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

internal class FullTextIndexRankCollectionImpl : ServiceClient<ServiceLocator<SchemaService>, SchemaService>, FullTextIndexRankCollection, IEnumerable<FullTextIndexRankComponent>, IEnumerable
{
	private readonly long RankProfileId;

	public FullTextIndexRankCollectionImpl(long RankProfileId, ServiceLocator<SchemaService> serviceLocator)
		: base(serviceLocator)
	{
		this.RankProfileId = RankProfileId;
	}

	public IEnumerator<FullTextIndexRankComponent> GetEnumerator()
	{
		List<FullTextIndexRankComponent> list = new List<FullTextIndexRankComponent>();
		IList<FullTextIndexRankComponentDTO> list2 = interceptor.Execute(() => base.Service.GetFullTextIndexRankCollection(RankProfileId));
		foreach (FullTextIndexRankComponentDTO item in list2)
		{
			list.Add(new FullTextIndexRankComponentImpl(RankProfileId, item, serviceLocator));
		}
		return list.GetEnumerator();
	}

	public FullTextIndexRankComponent Create(FullTextIndex fullTextIndexReference)
	{
		FullTextIndexRankComponentDTO dto = interceptor.Execute(() => base.Service.CreateFullTextIndexRankComponent(RankProfileId, fullTextIndexReference.Name));
		return new FullTextIndexRankComponentImpl(RankProfileId, dto, serviceLocator);
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}
}
