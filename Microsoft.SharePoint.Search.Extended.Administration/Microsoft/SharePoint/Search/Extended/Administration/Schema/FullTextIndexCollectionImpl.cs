using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

internal class FullTextIndexCollectionImpl : ServiceClient<ServiceLocator<SchemaService>, SchemaService>, FullTextIndexCollection, IEnumerable<FullTextIndex>, IEnumerable
{
	public FullTextIndex this[string name]
	{
		get
		{
			FullTextIndexDTO fullTextIndexDTO = interceptor.Execute(() => base.Service.GetFullTextIndex(name));
			if (fullTextIndexDTO == null)
			{
				return null;
			}
			return new FullTextIndexImpl(fullTextIndexDTO, serviceLocator);
		}
	}

	public FullTextIndexCollectionImpl(ServiceLocator<SchemaService> serviceLocator)
		: base(serviceLocator)
	{
	}

	public FullTextIndex Create(string name, string description)
	{
		FullTextIndexDTO dto = interceptor.Execute(() => base.Service.CreateFullTextIndexMinimal(name, description));
		return new FullTextIndexImpl(dto, serviceLocator);
	}

	public FullTextIndex Create(string name, string description, bool lemmatizationEnabled, bool deleteDisallowed)
	{
		FullTextIndexDTO dto = interceptor.Execute(() => base.Service.CreateFullTextIndex(name, description, lemmatizationEnabled, deleteDisallowed));
		return new FullTextIndexImpl(dto, serviceLocator);
	}

	public bool Contains(string name)
	{
		return interceptor.Execute(() => base.Service.ContainsFullTextIndex(name));
	}

	public IEnumerator<FullTextIndex> GetEnumerator()
	{
		Dictionary<string, FullTextIndex> dictionary = new Dictionary<string, FullTextIndex>();
		IList<FullTextIndexDTO> list = interceptor.Execute(() => base.Service.GetAllFullTextIndecies());
		foreach (FullTextIndexDTO item in list)
		{
			dictionary.Add(item.Name, new FullTextIndexImpl(item, serviceLocator));
		}
		return dictionary.Values.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}
}
