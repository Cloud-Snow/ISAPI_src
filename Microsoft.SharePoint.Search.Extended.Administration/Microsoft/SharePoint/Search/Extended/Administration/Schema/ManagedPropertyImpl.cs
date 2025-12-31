using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

internal class ManagedPropertyImpl : ServiceClient<ServiceLocator<SchemaService>, SchemaService>, ManagedProperty
{
	private readonly long ID;

	private FullTextIndexMappingCollection fullTextIndexMappingCollection;

	private long ResultFallBackRef;

	public string Name { get; private set; }

	public string Description { get; set; }

	public ManagedType Type { get; private set; }

	public bool Queryable { get; set; }

	public bool StemmingEnabled { get; set; }

	public bool RefinementEnabled { get; set; }

	public bool MergeCrawledProperties { get; set; }

	public bool SubstringEnabled { get; set; }

	public bool DeleteDisallowed { get; private set; }

	public bool MappingDisallowed { get; private set; }

	public int MaxIndexSize { get; set; }

	public int MaxResultSize { get; set; }

	public int DecimalPlaces { get; set; }

	public ManagedPropertySortableType SortableType { get; set; }

	public SummaryType SummaryType { get; set; }

	public bool IsMapped { get; set; }

	public ManagedPropertyImpl(ManagedPropertyDTO dto, ServiceLocator<SchemaService> serviceLocator)
		: base(serviceLocator)
	{
		DeleteDisallowed = dto.DeleteDisallowed;
		MappingDisallowed = dto.MappingDisallowed;
		Name = dto.Name;
		Description = dto.Description;
		Type = (ManagedType)dto.Type;
		Queryable = dto.Queryable;
		StemmingEnabled = dto.StemmingEnabled;
		MaxIndexSize = dto.MaxIndexSize;
		MaxResultSize = dto.MaxResultSize;
		DecimalPlaces = dto.DecimalPlaces;
		RefinementEnabled = dto.RefinementEnabled;
		MergeCrawledProperties = dto.MergeCrawledProperties;
		SortableType = (ManagedPropertySortableType)dto.SortableType;
		ResultFallBackRef = dto.ResultFallBackRef;
		SubstringEnabled = dto.SubstringEnabled;
		SummaryType = (SummaryType)dto.SummaryTypeValue;
		ID = dto.Id;
		IsMapped = dto.IsMapped;
	}

	public CrawledPropertyMapping GetCrawledPropertyMappings()
	{
		IList<CrawledPropertyDTO> list = interceptor.Execute(() => base.Service.GetCrawledPropertyMappings(ID));
		CrawledPropertyMapping crawledPropertyMapping = new CrawledPropertyMappingImpl();
		foreach (CrawledPropertyDTO item in list)
		{
			crawledPropertyMapping.Add(new CrawledPropertyImpl(item, serviceLocator));
		}
		return crawledPropertyMapping;
	}

	public void SetCrawledPropertyMappings(CrawledPropertyMapping cpm)
	{
		IList<CrawledPropertyDTO> CrawledPropertyDTOs = new List<CrawledPropertyDTO>();
		foreach (CrawledProperty item in cpm)
		{
			CrawledPropertyDTOs.Add(new CrawledPropertyDTO(item));
		}
		interceptor.ExecuteVoid(delegate
		{
			base.Service.SetCrawledPropertyMappings(ID, CrawledPropertyDTOs);
		});
	}

	public RefinerConfiguration GetRefinerConfiguration()
	{
		if (!RefinementEnabled)
		{
			throw new AdminException(ErrorCodeRes.RefinerConfigurationNotEnabledError);
		}
		RefinerConfigurationDTO dtoRC = interceptor.Execute(() => base.Service.GetRefinerConfiguration(ID));
		return new RefinerConfigurationImpl(dtoRC, serviceLocator);
	}

	public void SetRefinerConfiguration(RefinerConfiguration refinerConfiguration)
	{
		if (!RefinementEnabled)
		{
			throw new AdminException(ErrorCodeRes.RefinerConfigurationNotEnabledError);
		}
		interceptor.ExecuteVoid(delegate
		{
			base.Service.SetRefinerConfiguration(ID, new RefinerConfigurationDTO(refinerConfiguration));
		});
	}

	public FullTextIndexMappingCollection GetFullTextIndexMappings()
	{
		if (fullTextIndexMappingCollection == null)
		{
			fullTextIndexMappingCollection = new FullTextIndexMappingCollectionImpl(ID, serviceLocator);
		}
		return fullTextIndexMappingCollection;
	}

	public ManagedProperty GetResultFallBack()
	{
		if (SummaryType.Equals(SummaryType.Dynamic) && ResultFallBackRef != 0)
		{
			ManagedPropertyDTO dto = interceptor.Execute(() => base.Service.GetManagedPropertyById(ResultFallBackRef));
			return new ManagedPropertyImpl(dto, serviceLocator);
		}
		return null;
	}

	public void SetResultFallBack(ManagedProperty ResultFallBack)
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.SetResultFallback(ID, ResultFallBack.Name);
		});
		ManagedPropertyDTO managedPropertyDTO = interceptor.Execute(() => base.Service.GetManagedProperty(ResultFallBack.Name));
		ResultFallBackRef = managedPropertyDTO.Id;
	}

	public void Delete()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.DeleteManagedProperty(Name);
		});
	}

	public void Update()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.UpdateManagedProperty(new ManagedPropertyDTO(this));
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
		if (obj.GetType() != typeof(ManagedPropertyImpl))
		{
			return false;
		}
		return Equals((ManagedPropertyImpl)obj);
	}

	public bool Equals(ManagedPropertyImpl obj)
	{
		if (object.ReferenceEquals(null, obj))
		{
			return false;
		}
		if (object.ReferenceEquals(this, obj))
		{
			return true;
		}
		if (obj.ID == ID && obj.ResultFallBackRef == ResultFallBackRef && object.Equals(obj.Name, Name) && object.Equals(obj.Description, Description) && object.Equals(obj.Type, Type) && obj.Queryable.Equals(Queryable) && obj.StemmingEnabled.Equals(StemmingEnabled) && obj.RefinementEnabled.Equals(RefinementEnabled) && obj.MergeCrawledProperties.Equals(MergeCrawledProperties) && obj.SubstringEnabled.Equals(SubstringEnabled) && obj.DeleteDisallowed.Equals(DeleteDisallowed) && obj.MaxIndexSize == MaxIndexSize && obj.MaxResultSize == MaxResultSize && object.Equals(obj.SortableType, SortableType) && object.Equals(obj.SummaryType, SummaryType) && obj.MappingDisallowed.Equals(MappingDisallowed))
		{
			return obj.DecimalPlaces == DecimalPlaces;
		}
		return false;
	}

	public override int GetHashCode()
	{
		int hashCode = ID.GetHashCode();
		hashCode = (hashCode * 397) ^ ResultFallBackRef.GetHashCode();
		hashCode = (hashCode * 397) ^ ((Name != null) ? Name.GetHashCode() : 0);
		hashCode = (hashCode * 397) ^ ((Description != null) ? Description.GetHashCode() : 0);
		hashCode = (hashCode * 397) ^ Type.GetHashCode();
		hashCode = (hashCode * 397) ^ Queryable.GetHashCode();
		hashCode = (hashCode * 397) ^ StemmingEnabled.GetHashCode();
		hashCode = (hashCode * 397) ^ RefinementEnabled.GetHashCode();
		hashCode = (hashCode * 397) ^ MergeCrawledProperties.GetHashCode();
		hashCode = (hashCode * 397) ^ SubstringEnabled.GetHashCode();
		hashCode = (hashCode * 397) ^ DeleteDisallowed.GetHashCode();
		hashCode = (hashCode * 397) ^ MappingDisallowed.GetHashCode();
		hashCode = (hashCode * 397) ^ MaxIndexSize;
		hashCode = (hashCode * 397) ^ MaxResultSize;
		hashCode = (hashCode * 397) ^ DecimalPlaces;
		hashCode = (hashCode * 397) ^ SortableType.GetHashCode();
		hashCode = (hashCode * 397) ^ SummaryType.GetHashCode();
		return (hashCode * 397) ^ IsMapped.GetHashCode();
	}
}
