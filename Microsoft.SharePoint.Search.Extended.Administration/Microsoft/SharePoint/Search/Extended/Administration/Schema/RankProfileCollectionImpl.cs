using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

internal class RankProfileCollectionImpl : ServiceClient<ServiceLocator<SchemaService>, SchemaService>, RankProfileCollection, IEnumerable<RankProfile>, IEnumerable
{
	public RankProfile this[string Name]
	{
		get
		{
			RankProfileDTO dto = interceptor.Execute(() => base.Service.GetRankProfile(Name));
			return new RankProfileImpl(dto, serviceLocator);
		}
	}

	public RankProfileCollectionImpl(ServiceLocator<SchemaService> client)
		: base(client)
	{
	}

	public IEnumerator<RankProfile> GetEnumerator()
	{
		Dictionary<string, RankProfile> dictionary = new Dictionary<string, RankProfile>();
		IList<RankProfileDTO> list = interceptor.Execute(() => base.Service.GetAllRankProfiles());
		foreach (RankProfileDTO item in list)
		{
			dictionary.Add(item.Name, new RankProfileImpl(item, serviceLocator));
		}
		return dictionary.Values.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	public RankProfile Create(string Name)
	{
		RankProfileDTO dto = interceptor.Execute(() => base.Service.CreateRankProfileWithDefaults(Name));
		return new RankProfileImpl(dto, serviceLocator);
	}

	public RankProfile Create(string Name, RankProfile rankProfileTemplate)
	{
		string freshnessManagedPropertyName = null;
		if (rankProfileTemplate.FreshnessManagedPropertyReference != null)
		{
			freshnessManagedPropertyName = rankProfileTemplate.FreshnessManagedPropertyReference.Name;
		}
		RankProfileDTO rankProfileDTO = new RankProfileDTO(rankProfileTemplate)
		{
			FreshnessManagedPropertyName = freshnessManagedPropertyName
		};
		RankProfileDTO dto = interceptor.Execute(() => base.Service.CreateRankProfile(Name, rankProfileDTO));
		return new RankProfileImpl(dto, serviceLocator);
	}

	public bool Contains(string name)
	{
		return interceptor.Execute(() => base.Service.ContainsRankProfile(name));
	}
}
