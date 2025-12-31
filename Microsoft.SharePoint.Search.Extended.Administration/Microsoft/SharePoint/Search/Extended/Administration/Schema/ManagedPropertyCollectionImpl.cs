using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

internal class ManagedPropertyCollectionImpl : ServiceClient<ServiceLocator<SchemaService>, SchemaService>, ManagedPropertyCollection, IEnumerable<ManagedProperty>, IEnumerable
{
	public ManagedProperty this[string Name]
	{
		get
		{
			ManagedPropertyDTO dto = interceptor.Execute(() => base.Service.GetManagedProperty(Name));
			return new ManagedPropertyImpl(dto, serviceLocator);
		}
	}

	public ManagedPropertyCollectionImpl(ServiceLocator<SchemaService> serviceLocator)
		: base(serviceLocator)
	{
	}

	public IEnumerator<ManagedProperty> GetEnumerator()
	{
		Dictionary<string, ManagedProperty> dictionary = new Dictionary<string, ManagedProperty>();
		IList<ManagedPropertyDTO> list = interceptor.Execute(() => base.Service.GetAllManagedProperties());
		foreach (ManagedPropertyDTO item in list)
		{
			dictionary.Add(item.Name, new ManagedPropertyImpl(item, serviceLocator));
		}
		return dictionary.Values.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	public ManagedProperty Create(string Name, string Description, ManagedType Type)
	{
		ManagedPropertyDTO dto = interceptor.Execute(() => base.Service.CreateManagedPropertyMinimal(Name, Description, (int)Type));
		return new ManagedPropertyImpl(dto, serviceLocator);
	}

	public ManagedProperty Create(string Name, string Description, ManagedType Type, bool queryable, ManagedPropertySortableType sortableType, bool enableLemmatization, SummaryType summaryType, bool mappingDisallowed, bool deleteDisallowed)
	{
		ManagedPropertyDTO dto = interceptor.Execute(() => base.Service.CreateManagedProperty(Name, Description, (int)Type, queryable, (int)sortableType, enableLemmatization, (int)summaryType, mappingDisallowed, deleteDisallowed));
		return new ManagedPropertyImpl(dto, serviceLocator);
	}

	public bool Contains(string name)
	{
		return interceptor.Execute(() => base.Service.ContainsManagedProperty(name));
	}
}
