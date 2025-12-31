using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed;

[DataContract]
internal sealed class Preview
{
	[DataMember]
	public string Url { get; set; }

	[DataMember]
	public string ImageInBase64 { get; set; }

	[DataMember]
	public string ContentType { get; set; }

	public Preview()
	{
		Url = string.Empty;
		ImageInBase64 = string.Empty;
		ContentType = string.Empty;
	}
}
