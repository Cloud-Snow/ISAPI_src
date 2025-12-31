using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

internal class ManagedPropertyBoostCollectionImpl : ServiceClient<ServiceLocator<SchemaService>, SchemaService>, ManagedPropertyBoostCollection, IEnumerable<ManagedPropertyBoostComponent>, IEnumerable
{
	private readonly long RankProfileId;

	public ManagedPropertyBoostCollectionImpl(long RankProfileId, ServiceLocator<SchemaService> serviceLocator)
		: base(serviceLocator)
	{
		this.RankProfileId = RankProfileId;
	}

	public IEnumerator<ManagedPropertyBoostComponent> GetEnumerator()
	{
		List<ManagedPropertyBoostComponent> list = new List<ManagedPropertyBoostComponent>();
		IList<ManagedPropertyBoostComponentDTO> list2 = interceptor.Execute(() => base.Service.GetManagedPropertyBoostCollection(RankProfileId));
		foreach (ManagedPropertyBoostComponentDTO item in list2)
		{
			list.Add(new ManagedPropertyBoostComponentImpl(RankProfileId, item, serviceLocator));
		}
		return list.GetEnumerator();
	}

	public ManagedPropertyBoostComponent Create(ManagedProperty managedPropertyReference, string BoostValue)
	{
		ManagedPropertyBoostComponentDTO dto = interceptor.Execute(() => base.Service.CreateManagedPropertyBoostComponent(RankProfileId, managedPropertyReference.Name, BoostValue));
		return new ManagedPropertyBoostComponentImpl(RankProfileId, dto, serviceLocator);
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}
}
