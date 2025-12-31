using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class FullTextIndexRankComponentDTO
{
	[DataMember]
	public string FullTextIndexReference;

	[DataMember]
	public int ProximityWeight;

	[DataMember]
	public int ContextWeight;

	public FullTextIndexRankComponentDTO(string FullTextIndexReference)
	{
		this.FullTextIndexReference = FullTextIndexReference;
	}
}
