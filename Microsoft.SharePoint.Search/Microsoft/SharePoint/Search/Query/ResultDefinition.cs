using System;
using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Query;

[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
[Obsolete("This structure is obsolete now. It will be totally removed in O16 codebase and should not be used in new applications.")]
public struct ResultDefinition
{
	[DataMember]
	public string Sentence;

	[DataMember]
	public int TermOffset;

	[DataMember]
	public int TermLength;

	[DataMember]
	public string DocHref;

	[DataMember]
	public string DocTitle;
}
