using System.Runtime.Serialization;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class RankProfileDTO
{
	[DataMember]
	public string Name;

	[DataMember]
	public bool isDefault;

	[DataMember]
	public string RankModelName;

	[DataMember]
	public long StopWordThreshold;

	[DataMember]
	public long PositionStopWordThreshold;

	[DataMember]
	public int QualityWeight;

	[DataMember]
	public int AuthorityWeight;

	[DataMember]
	public int QueryAuthorityWeight;

	[DataMember]
	public int FreshnessWeight;

	[DataMember]
	public int FreshnessResolution;

	[DataMember]
	public string FreshnessManagedPropertyName;

	[DataMember]
	public long ID { get; set; }

	public RankProfileDTO(string Name)
	{
		this.Name = Name;
	}

	public RankProfileDTO(RankProfile rp)
	{
		Name = rp.Name;
		isDefault = rp.isDefault;
		RankModelName = rp.RankModelName;
		StopWordThreshold = rp.StopWordThreshold;
		PositionStopWordThreshold = rp.PositionStopWordThreshold;
		QualityWeight = rp.QualityWeight;
		AuthorityWeight = rp.AuthorityWeight;
		QueryAuthorityWeight = rp.QueryAuthorityWeight;
		FreshnessWeight = rp.FreshnessWeight;
		FreshnessResolution = (int)rp.FreshnessResolution;
	}
}
