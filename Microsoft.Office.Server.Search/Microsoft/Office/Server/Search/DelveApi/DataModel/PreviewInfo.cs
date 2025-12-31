using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel;

[DataContract]
internal class PreviewInfo
{
	[DataMember]
	public string Address { get; set; }

	[DataMember]
	public int? Width { get; set; }

	[DataMember]
	public int? Height { get; set; }
}
