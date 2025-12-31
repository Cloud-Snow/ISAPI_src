using System.Collections.Generic;
using System.Net;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel.Yammer;

[DataContract]
internal class YammerCommentCountResponse : Dictionary<string, Microsoft.Office.Server.Search.DelveApi.DataModel.Yammer.YammerCommentCount>, IVersionable<Microsoft.Office.Server.Search.DelveApi.DataModel.Yammer.YammerCommentCountResponse>
{
	public Microsoft.Office.Server.Search.DelveApi.DataModel.Yammer.YammerCommentCountResponse ToVersion(int version)
	{
		if (version == 1)
		{
			return this;
		}
		throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.UnsupportedVersionRequested, "Unsupported version requested.", HttpStatusCode.NotAcceptable);
	}
}
