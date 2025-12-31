using System;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

internal class CrawledPropertyImpl : ServiceClient<ServiceLocator<SchemaService>, SchemaService>, CrawledProperty
{
	private readonly int variantType;

	private readonly bool isNameEnum;

	private readonly string name;

	private readonly Guid propset;

	private readonly string categoryName;

	private readonly bool isMultiValued;

	private readonly long ID;

	public string CategoryName => categoryName;

	public bool IsMappedToContents { get; set; }

	public bool IsNameEnum => isNameEnum;

	public bool IsMultiValued => isMultiValued;

	public string Name => name;

	public Guid Propset => propset;

	public int VariantType => variantType;

	public CrawledPropertyImpl(CrawledPropertyDTO dto, ServiceLocator<SchemaService> serviceLocator)
		: base(serviceLocator)
	{
		name = dto.Name;
		propset = dto.Propset;
		variantType = dto.VariantType;
		categoryName = dto.CategoryName;
		isNameEnum = dto.IsNameEnum;
		isMultiValued = dto.IsMultiValued;
		IsMappedToContents = dto.IsMappedToContents;
		ID = dto.Id;
	}

	public void Update()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.UpdateCrawledProperty(new CrawledPropertyDTO(this)
			{
				Id = ID
			});
		});
	}

	public IEnumerable<ManagedProperty> GetMappedManagedProperties()
	{
		IList<ManagedProperty> list = new List<ManagedProperty>();
		IList<ManagedPropertyDTO> list2 = interceptor.Execute(() => base.Service.GetMappedManagedProperties(ID));
		foreach (ManagedPropertyDTO item2 in list2)
		{
			ManagedProperty item = new ManagedPropertyImpl(item2, serviceLocator);
			list.Add(item);
		}
		return list;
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
		if (obj.GetType() != typeof(CrawledPropertyImpl))
		{
			return false;
		}
		return Equals((CrawledPropertyImpl)obj);
	}

	public bool Equals(CrawledPropertyImpl obj)
	{
		if (object.ReferenceEquals(null, obj))
		{
			return false;
		}
		if (object.ReferenceEquals(this, obj))
		{
			return true;
		}
		if (obj.variantType == variantType && obj.isNameEnum.Equals(isNameEnum) && object.Equals(obj.name, name) && obj.propset.Equals(propset) && object.Equals(obj.categoryName, categoryName) && obj.isMultiValued.Equals(isMultiValued) && obj.ID == ID)
		{
			return obj.IsMappedToContents.Equals(IsMappedToContents);
		}
		return false;
	}

	public override int GetHashCode()
	{
		int num = variantType;
		num = (num * 397) ^ isNameEnum.GetHashCode();
		num = (num * 397) ^ ((name != null) ? name.GetHashCode() : 0);
		num = (num * 397) ^ propset.GetHashCode();
		num = (num * 397) ^ ((categoryName != null) ? categoryName.GetHashCode() : 0);
		num = (num * 397) ^ isMultiValued.GetHashCode();
		num = (num * 397) ^ ID.GetHashCode();
		return (num * 397) ^ IsMappedToContents.GetHashCode();
	}
}
