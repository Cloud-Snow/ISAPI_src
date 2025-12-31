using System;
using System.Net;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed;

[DataContract]
internal sealed class EmbedItem : IVersionable<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem>
{
	[DataMember]
	public string Title { get; set; }

	[DataMember]
	public Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.Preview DocumentPreview { get; set; }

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
	public Microsoft.Office.Server.Search.DelveApi.DataModel.ActivityCounts Counts { get; set; }

	[DataMember]
	public string Location { get; set; }

	[DataMember]
	public Uri LocationUrl { get; set; }

	[DataMember]
	public string EmbedHtml { get; set; }

	[IgnoreDataMember]
	public string[] DocVizRequestParameters { get; set; }

	[IgnoreDataMember]
	public Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.DelveLink DelveLink { get; set; }

	[IgnoreDataMember]
	public string FileExtension { get; set; }

	[IgnoreDataMember]
	public string SecondaryFileExtension { get; set; }

	[IgnoreDataMember]
	public Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.DelveLink DelveLinkEssentials { get; set; }

	public Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem ToVersion(int version)
	{
		if (version == 1)
		{
			return this;
		}
		throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.UnsupportedVersionRequested, "Unsupported version requested.", HttpStatusCode.NotAcceptable);
	}
}
