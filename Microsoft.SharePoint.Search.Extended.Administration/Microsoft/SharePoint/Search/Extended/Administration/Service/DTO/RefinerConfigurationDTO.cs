using System.Runtime.Serialization;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class RefinerConfigurationDTO
{
	[DataMember]
	public int RefinementType;

	[DataMember]
	public float? Divisor;

	[DataMember]
	public int? Intervals;

	[DataMember]
	public int? Resolution;

	[DataMember]
	public int? Algorithm;

	[DataMember]
	public string DefaultValue;

	[DataMember]
	public int? CutoffMaxBucket;

	[DataMember]
	public int? Anchoring;

	[DataMember]
	public long? ID { get; set; }

	public RefinerConfigurationDTO()
	{
	}

	public RefinerConfigurationDTO(float? Divisor, int? Intervals, int? Resolution, int? Algorithm, string DefaultValue, int? CutoffMaxBucket, int? Anchoring, int RefinementType)
	{
		this.Resolution = Resolution;
		this.CutoffMaxBucket = CutoffMaxBucket;
		this.Divisor = Divisor;
		this.Intervals = Intervals;
		this.Algorithm = Algorithm;
		this.DefaultValue = DefaultValue;
		this.Anchoring = Anchoring;
		this.RefinementType = RefinementType;
	}

	public RefinerConfigurationDTO(RefinerConfiguration rc)
		: this(rc.Divisor, rc.Intervals, rc.Resolution, (int?)rc.Algorithm, rc.DefaultValue, rc.CutoffMaxBuckets, (int?)rc.Anchoring, (int)rc.RefinementType)
	{
	}
}
