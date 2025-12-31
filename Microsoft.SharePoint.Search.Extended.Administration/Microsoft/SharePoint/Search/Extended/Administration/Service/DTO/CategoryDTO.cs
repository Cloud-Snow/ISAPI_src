using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class CategoryDTO
{
	[DataMember]
	public string Name;

	[DataMember]
	public long ID { get; set; }

	[DataMember]
	public int CrawledPropertyCount { get; set; }

	[DataMember]
	public bool DiscoverNewProperties { get; set; }

	[DataMember]
	public bool MapToContents { get; set; }

	public CategoryDTO(string Name)
	{
		this.Name = Name;
	}
}
