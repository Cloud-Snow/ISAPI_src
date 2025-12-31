using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class ManagedPropertyBoostComponentDTO
{
	[DataMember]
	public string BoostValue;

	[DataMember]
	public string ManagedPropertyName;

	[DataMember]
	public long Id { get; set; }

	public ManagedPropertyBoostComponentDTO(string BoostValue, string ManagedPropertyName)
	{
		this.BoostValue = BoostValue;
		this.ManagedPropertyName = ManagedPropertyName;
	}
}
