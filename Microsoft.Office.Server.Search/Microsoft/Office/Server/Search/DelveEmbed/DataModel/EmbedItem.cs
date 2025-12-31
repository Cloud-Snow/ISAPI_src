using System;
using System.Net;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.DelveEmbed.DataModel;

[DataContract]
internal sealed class EmbedItem : IVersionable<Microsoft.Office.Server.Search.DelveEmbed.DataModel.EmbedItem>
{
	[DataMember]
	public string Title { get; set; }

	[DataMember]
	public Uri DocumentPreviewURL { get; set; }

	[DataMember]
	public string Summary { get; set; }

	[DataMember]
	public string FileType { get; set; }

	[DataMember]
	public string ItemType { get; set; }

	[DataMember]
	public string ItemIcon { get; set; }

	[DataMember]
	public Uri DocumentUrl { get; set; }

	[DataMember]
	public Microsoft.Office.Server.Search.DelveEmbed.DataModel.ActivityCounts Counts { get; set; }

	[DataMember]
	public string Location { get; set; }

	[DataMember]
	public Uri LocationUrl { get; set; }

	[DataMember]
	public string EmbedHtml { get; set; }

	[IgnoreDataMember]
	public Microsoft.Office.Server.Search.DelveEmbed.DataModel.DocVizParameters DocVizRequestParameters { get; set; }

	[IgnoreDataMember]
	public Microsoft.Office.Server.Search.DelveEmbed.DataModel.Preview DocVizPreview { get; set; }

	[IgnoreDataMember]
	public Microsoft.Office.Server.Search.DelveEmbed.DataModel.DelveLink DelveLink { get; set; }

	[IgnoreDataMember]
	public string FileExtension { get; set; }

	[IgnoreDataMember]
	public string SecondaryFileExtension { get; set; }

	[IgnoreDataMember]
	public Microsoft.Office.Server.Search.DelveEmbed.DataModel.DelveLink DelveLinkEssentials { get; set; }

	public Microsoft.Office.Server.Search.DelveEmbed.DataModel.EmbedItem ToVersion(int version)
	{
		if (version == 1)
		{
			return this;
		}
		throw new Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.UnsupportedVersionRequested, "Unsupported version requested.", HttpStatusCode.NotAcceptable);
	}
}
