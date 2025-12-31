using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class FullTextIndexMappingDTO
{
	[DataMember]
	public string ManagedPropertyName;

	[DataMember]
	public string FullTextIndexName;

	[DataMember]
	public int ImportanceLevel;

	public FullTextIndexMappingDTO(string ManagedPropertyName, string FullTextIndexName, int ImportanceLevel)
	{
		this.ManagedPropertyName = ManagedPropertyName;
		this.FullTextIndexName = FullTextIndexName;
		this.ImportanceLevel = ImportanceLevel;
	}
}
