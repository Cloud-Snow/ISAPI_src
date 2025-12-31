using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

internal class CategoryCollectionImpl : ServiceClient<ServiceLocator<SchemaService>, SchemaService>, CategoryCollection, IEnumerable<Category>, IEnumerable
{
	public int Count => interceptor.Execute(() => base.Service.GetAllCategories())?.Count ?? 0;

	public Category this[Guid propset]
	{
		get
		{
			CategoryDTO categoryDTO = interceptor.Execute(() => base.Service.GetCategory(propset));
			if (categoryDTO == null)
			{
				return null;
			}
			return new CategoryImpl(categoryDTO, serviceLocator);
		}
	}

	public Category this[string name]
	{
		get
		{
			CategoryDTO categoryDTO = interceptor.Execute(() => base.Service.GetCategoryByName(name));
			if (categoryDTO == null)
			{
				return null;
			}
			return new CategoryImpl(categoryDTO, serviceLocator);
		}
	}

	public CategoryCollectionImpl(ServiceLocator<SchemaService> serviceLocator)
		: base(serviceLocator)
	{
	}

	public bool Contains(Guid propset)
	{
		return interceptor.Execute(() => base.Service.ContainsCategory(propset));
	}

	public bool Contains(string name)
	{
		return interceptor.Execute(() => base.Service.ContainsCategoryByName(name));
	}

	public Category Create(string name, Guid propset)
	{
		CategoryDTO dto = interceptor.Execute(() => base.Service.CreateCategoryProperty(name, propset));
		return new CategoryImpl(dto, serviceLocator);
	}

	public IEnumerator<Category> GetEnumerator()
	{
		IList<CategoryDTO> list = interceptor.Execute(() => base.Service.GetAllCategories());
		IDictionary<long, Category> dictionary = new Dictionary<long, Category>();
		foreach (CategoryDTO item in list)
		{
			dictionary.Add(item.ID, new CategoryImpl(item, serviceLocator));
		}
		return dictionary.Values.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}
}
