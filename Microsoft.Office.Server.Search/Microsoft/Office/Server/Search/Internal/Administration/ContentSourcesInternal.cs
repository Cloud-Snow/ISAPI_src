using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.Internal.Administration;

[DataContract]
internal struct ContentSourcesInternal
{
	[DataMember]
	public Microsoft.Office.Server.Search.Internal.Administration.ContentSourceInternal[] contentSourcesInternal;

	[DataMember]
	public string metadata;
}
