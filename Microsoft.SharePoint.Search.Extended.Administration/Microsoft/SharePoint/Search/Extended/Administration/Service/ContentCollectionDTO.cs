using System;
using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class ContentCollectionDTO
{
	[DataMember]
	public string Name;

	[DataMember]
	public string Description;

	[DataMember]
	public string Pipeline;

	[DataMember]
	public string Created;

	[DataMember]
	public string Cleared;

	[DataMember]
	public int NumDocs;

	[DataMember]
	public DateTime? LastInput;

	public ContentCollectionDTO(string name, string description, string pipeline, string created, string cleared)
		: this(name, description, pipeline, created, cleared, null, 0)
	{
	}

	public ContentCollectionDTO(string name, string description, string pipeline, string created, string cleared, DateTime? lastInput, int numDocs)
	{
		Name = name;
		Description = description;
		Pipeline = pipeline;
		Created = created;
		Cleared = cleared;
		LastInput = lastInput;
		NumDocs = numDocs;
	}
}
