using System.Runtime.Serialization;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class ManagedPropertyDTO
{
	[DataMember]
	public string Name;

	[DataMember]
	public string Description;

	[DataMember]
	public int Type;

	[DataMember]
	public bool Queryable;

	[DataMember]
	public int SortableType;

	[DataMember]
	public bool StemmingEnabled;

	[DataMember]
	public int MaxIndexSize;

	[DataMember]
	public int MaxResultSize;

	[DataMember]
	public bool DeleteDisallowed;

	[DataMember]
	public bool MappingDisallowed;

	[DataMember]
	public bool RefinementEnabled;

	[DataMember]
	public bool MergeCrawledProperties;

	[DataMember]
	public int SummaryTypeValue;

	[DataMember]
	public bool SubstringEnabled;

	[DataMember]
	public long ResultFallBackRef;

	[DataMember]
	public int DecimalPlaces;

	[DataMember]
	public bool IsMapped;

	[DataMember]
	public long Id { get; set; }

	public ManagedPropertyDTO(string Name, string Description, int Type)
	{
		this.Name = Name;
		this.Description = Description;
		this.Type = Type;
	}

	public ManagedPropertyDTO(string Name, string Description, int Type, bool Queryable, bool StemmingEnabled, int MaxIndexSize, int MaxResultSize, bool DeleteDisallowed, bool MappingDisallowed, bool RefinementEnabled, bool MergeCrawledProperties, int SortableType, bool SubstringEnabled, int SummaryTypeValue, int DecimalPlaces, bool IsMapped)
	{
		this.Name = Name;
		this.Description = Description;
		this.Type = Type;
		this.Queryable = Queryable;
		this.MaxIndexSize = MaxIndexSize;
		this.MaxResultSize = MaxResultSize;
		this.StemmingEnabled = StemmingEnabled;
		this.MergeCrawledProperties = MergeCrawledProperties;
		this.RefinementEnabled = RefinementEnabled;
		this.DeleteDisallowed = DeleteDisallowed;
		this.MappingDisallowed = MappingDisallowed;
		this.SortableType = SortableType;
		this.SubstringEnabled = SubstringEnabled;
		this.SummaryTypeValue = SummaryTypeValue;
		this.DecimalPlaces = DecimalPlaces;
		this.IsMapped = IsMapped;
	}

	public ManagedPropertyDTO(ManagedProperty mp)
		: this(mp.Name, mp.Description, (int)mp.Type, mp.Queryable, mp.StemmingEnabled, mp.MaxIndexSize, mp.MaxResultSize, mp.DeleteDisallowed, mp.MappingDisallowed, mp.RefinementEnabled, mp.MergeCrawledProperties, (int)mp.SortableType, mp.SubstringEnabled, (int)mp.SummaryType, mp.DecimalPlaces, mp.IsMapped)
	{
	}
}
