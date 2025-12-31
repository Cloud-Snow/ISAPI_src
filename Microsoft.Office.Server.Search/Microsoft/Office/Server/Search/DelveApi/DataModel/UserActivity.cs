using System.Collections.Generic;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel;

[DataContract]
internal sealed class UserActivity
{
	[DataMember]
	public List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> RecentlyModified { get; set; }
}
