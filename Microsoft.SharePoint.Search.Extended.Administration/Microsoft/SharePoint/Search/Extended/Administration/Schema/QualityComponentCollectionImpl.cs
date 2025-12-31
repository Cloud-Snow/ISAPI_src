using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

internal class QualityComponentCollectionImpl : ServiceClient<ServiceLocator<SchemaService>, SchemaService>, QualityComponentCollection, IEnumerable<QualityComponent>, IEnumerable
{
	private readonly long RankProfileId;

	public QualityComponentCollectionImpl(long RankProfileId, ServiceLocator<SchemaService> serviceLocator)
		: base(serviceLocator)
	{
		this.RankProfileId = RankProfileId;
	}

	public IEnumerator<QualityComponent> GetEnumerator()
	{
		List<QualityComponent> list = new List<QualityComponent>();
		IList<QualityComponentDTO> list2 = interceptor.Execute(() => base.Service.GetQualityComponentCollection(RankProfileId));
		foreach (QualityComponentDTO item in list2)
		{
			list.Add(new QualityComponentImpl(RankProfileId, item, serviceLocator));
		}
		return list.GetEnumerator();
	}

	public QualityComponent Create(ManagedProperty managedPropertyReference, int Weight)
	{
		QualityComponentDTO dto = interceptor.Execute(() => base.Service.CreateQualityComponent(RankProfileId, managedPropertyReference.Name, Weight));
		return new QualityComponentImpl(RankProfileId, dto, serviceLocator);
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}
}
