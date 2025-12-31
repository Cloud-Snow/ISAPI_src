using System;
using System.Runtime.Serialization;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class CrawledPropertyDTO
{
	[DataMember]
	public string CategoryName;

	[DataMember]
	public bool IsMappedToContents;

	[DataMember]
	public bool IsNameEnum;

	[DataMember]
	public string Name;

	[DataMember]
	public Guid Propset;

	[DataMember]
	public int VariantType;

	[DataMember]
	public bool IsMultiValued;

	[DataMember]
	public long Id { get; set; }

	public CrawledPropertyDTO(string CategoryName, bool IsMappedToContents, bool IsNameEnum, string Name, Guid Propset, int VariantType, bool IsMultiValued)
	{
		this.CategoryName = CategoryName;
		this.IsMappedToContents = IsMappedToContents;
		this.IsNameEnum = IsNameEnum;
		this.Name = Name;
		this.Propset = Propset;
		this.VariantType = VariantType;
		this.IsMultiValued = IsMultiValued;
	}

	public CrawledPropertyDTO(string Name, Guid Propset, int VariantType)
	{
		this.Name = Name;
		this.Propset = Propset;
		this.VariantType = VariantType;
	}

	public CrawledPropertyDTO(CrawledProperty cp)
		: this(cp.CategoryName, cp.IsMappedToContents, cp.IsNameEnum, cp.Name, cp.Propset, cp.VariantType, cp.IsMultiValued)
	{
	}
}
