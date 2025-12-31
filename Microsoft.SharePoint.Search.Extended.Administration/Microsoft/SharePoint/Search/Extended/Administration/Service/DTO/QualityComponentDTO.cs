using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class QualityComponentDTO
{
	[DataMember]
	public int Weight;

	[DataMember]
	public string ManagedPropertyName;

	public QualityComponentDTO(int Weight, string ManagedPropertyName)
	{
		this.Weight = Weight;
		this.ManagedPropertyName = ManagedPropertyName;
	}
}
