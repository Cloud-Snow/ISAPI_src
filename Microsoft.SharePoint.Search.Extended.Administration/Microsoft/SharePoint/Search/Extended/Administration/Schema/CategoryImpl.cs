using System;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

internal class CategoryImpl : ServiceClient<ServiceLocator<SchemaService>, SchemaService>, Category
{
	private readonly long Id;

	public int CrawledPropertyCount => interceptor.Execute(() => base.Service.GetAllCrawledPropertiesCount(Id));

	public bool DiscoverNewProperties { get; set; }

	public bool MapToContents { get; set; }

	public string Name { get; set; }

	public CategoryImpl(CategoryDTO dto, ServiceLocator<SchemaService> serviceLocator)
		: base(serviceLocator)
	{
		Name = dto.Name;
		DiscoverNewProperties = dto.DiscoverNewProperties;
		MapToContents = dto.MapToContents;
		Id = dto.ID;
	}

	public CrawledProperty CreateCrawledProperty(string propertyName, Guid propset, int variantType)
	{
		CrawledPropertyDTO dto = interceptor.Execute(() => base.Service.CreateCrawledProperty(propertyName, propset, variantType));
		return new CrawledPropertyImpl(dto, serviceLocator);
	}

	public void Delete()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.DeleteCategory(Id);
		});
	}

	public void DeleteUnmappedProperties()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.DeleteUnmappedProperties(Id);
		});
	}

	public IEnumerable<CrawledProperty> GetUnmappedCrawledProperties()
	{
		IList<CrawledPropertyDTO> list = interceptor.Execute(() => base.Service.GetUnmappedCrawledProperties(Id));
		IList<CrawledProperty> list2 = new List<CrawledProperty>();
		foreach (CrawledPropertyDTO item in list)
		{
			list2.Add(new CrawledPropertyImpl(item, serviceLocator));
		}
		return list2;
	}

	public IEnumerable<CrawledProperty> GetAllCrawledProperties()
	{
		List<CrawledProperty> list = new List<CrawledProperty>();
		IList<CrawledPropertyDTO> list2 = interceptor.Execute(() => base.Service.GetAllCrawledProperties(Id));
		foreach (CrawledPropertyDTO item in list2)
		{
			list.Add(new CrawledPropertyImpl(item, serviceLocator));
		}
		return list;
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

	public CrawledProperty GetCrawledProperty(Guid propset, string name, int variantType)
	{
		CrawledPropertyDTO crawledPropertyDTO = interceptor.Execute(() => base.Service.GetCrawledProperty(propset, name, variantType));
		if (crawledPropertyDTO == null)
		{
			return null;
		}
		return new CrawledPropertyImpl(crawledPropertyDTO, serviceLocator);
	}

	public IEnumerable<CrawledProperty> QueryCrawledProperties(string filter, int offset, int count)
	{
		IList<CrawledPropertyDTO> list = interceptor.Execute(() => base.Service.QueryCrawledProperties(Name, filter, offset, count));
		IList<CrawledProperty> list2 = new List<CrawledProperty>();
		foreach (CrawledPropertyDTO item in list)
		{
			list2.Add(new CrawledPropertyImpl(item, serviceLocator));
		}
		return list2;
	}

	public PropsetMappingCollection GetPropsetMappings()
	{
		IList<Guid> list = interceptor.Execute(() => base.Service.GetPropsetCategoryMappings(Id));
		PropsetMappingCollection propsetMappingCollection = new PropsetCategoryMappingCollectionImpl();
		foreach (Guid item in list)
		{
			propsetMappingCollection.Add(item);
		}
		return propsetMappingCollection;
	}

	public void SetPropsetMappings(PropsetMappingCollection propsetMappingCollection)
	{
		List<Guid> propsets = new List<Guid>();
		foreach (Guid item in propsetMappingCollection)
		{
			propsets.Add(item);
		}
		interceptor.ExecuteVoid(delegate
		{
			base.Service.SetPropsetCategoryMappings(Id, propsets);
		});
	}

	public void Update()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.UpdateCategory(new CategoryDTO(Name)
			{
				ID = Id,
				DiscoverNewProperties = DiscoverNewProperties,
				MapToContents = MapToContents
			});
		});
	}

	public override bool Equals(object obj)
	{
		if (object.ReferenceEquals(null, obj))
		{
			return false;
		}
		if (object.ReferenceEquals(this, obj))
		{
			return true;
		}
		if (obj.GetType() != typeof(CategoryImpl))
		{
			return false;
		}
		return Equals((CategoryImpl)obj);
	}

	public bool Equals(CategoryImpl obj)
	{
		if (object.ReferenceEquals(null, obj))
		{
			return false;
		}
		if (object.ReferenceEquals(this, obj))
		{
			return true;
		}
		if (obj.Id == Id && obj.DiscoverNewProperties.Equals(DiscoverNewProperties) && obj.MapToContents.Equals(MapToContents))
		{
			return object.Equals(obj.Name, Name);
		}
		return false;
	}

	public override int GetHashCode()
	{
		int hashCode = Id.GetHashCode();
		hashCode = (hashCode * 397) ^ DiscoverNewProperties.GetHashCode();
		hashCode = (hashCode * 397) ^ MapToContents.GetHashCode();
		return (hashCode * 397) ^ ((Name != null) ? Name.GetHashCode() : 0);
	}
}
