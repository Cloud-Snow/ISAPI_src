using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel;

internal class RelatedContent : IVersionable<Microsoft.Office.Server.Search.DelveApi.DataModel.RelatedContent>
{
	[DataMember]
	public IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> RelatedItems { get; private set; }

	[DataMember]
	public IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> RelatedPeople { get; private set; }

	public RelatedContent(IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> relatedPeople, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> relatedItems)
	{
		RelatedPeople = relatedPeople;
		RelatedItems = relatedItems;
	}

	public Microsoft.Office.Server.Search.DelveApi.DataModel.RelatedContent ToVersion(int version)
	{
		if (version == 1)
		{
			return this;
		}
		if (version >= 1 && version < 1)
		{
			return new Microsoft.Office.Server.Search.DelveApi.DataModel.RelatedContent(RelatedPeople.Select((Microsoft.Office.Server.Search.DelveApi.DataModel.User x) => x.ToVersion(version)).ToList(), RelatedItems.Select((Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem x) => x.ToVersion(version)).ToList());
		}
		throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.UnsupportedVersionRequested, "Unsupported version requested.", HttpStatusCode.NotAcceptable);
	}
}
