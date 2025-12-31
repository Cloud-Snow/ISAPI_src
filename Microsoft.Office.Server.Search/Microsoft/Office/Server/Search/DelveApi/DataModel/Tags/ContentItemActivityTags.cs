using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel.Tags;

[DataContract]
internal class ContentItemActivityTags : IVersionable<Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ContentItemActivityTags>
{
	[DataMember]
	public ulong DocumentId { get; set; }

	[DataMember]
	public IList<Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag> ActivityTags { get; set; }

	public Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ContentItemActivityTags ToVersion(int version)
	{
		if (version == 1)
		{
			return this;
		}
		if (version >= 1 && version < 1)
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ContentItemActivityTags contentItemActivityTags = new Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ContentItemActivityTags();
			contentItemActivityTags.DocumentId = DocumentId;
			contentItemActivityTags.ActivityTags = ActivityTags.Select((Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag x) => x.ToVersion(version)).ToList();
			return contentItemActivityTags;
		}
		throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.UnsupportedVersionRequested, "Unsupported version requested.", HttpStatusCode.NotAcceptable);
	}
}
