using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.EmailDigest;

[DataContract]
internal class TidbitData
{
	[DataMember]
	internal Microsoft.Office.Server.Search.EmailDigest.UserPicture UserPicture { get; set; }

	[DataMember]
	internal Microsoft.Office.Server.Search.EmailDigest.Person Person { get; set; }

	[DataMember]
	internal string UserAction { get; set; }

	[DataMember]
	internal int GraphEdgeType { get; set; }

	[DataMember]
	internal string IndexUserId { get; set; }

	[DataMember]
	internal string NumberOfActors { get; set; }

	[DataMember]
	internal string LinkToPersonsDelve { get; set; }
}
