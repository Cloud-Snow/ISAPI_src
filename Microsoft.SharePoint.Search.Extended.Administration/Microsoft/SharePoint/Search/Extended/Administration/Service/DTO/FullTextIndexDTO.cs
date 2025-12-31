using System.Runtime.Serialization;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class FullTextIndexDTO
{
	[DataMember]
	public string Name;

	[DataMember]
	public string Description;

	[DataMember]
	public bool StemmingEnabled;

	[DataMember]
	public bool isDefault;

	[DataMember]
	public bool DeleteDisallowed;

	[DataMember]
	public long Id { get; set; }

	public FullTextIndexDTO(string name, string description, bool lemmatizationEnabled)
		: this(name, description, lemmatizationEnabled, IsDefault: false, deleteDisallowed: false)
	{
	}

	public FullTextIndexDTO(string name, string description, bool stemmingEnabled, bool IsDefault, bool deleteDisallowed)
	{
		Name = name;
		Description = description;
		StemmingEnabled = stemmingEnabled;
		isDefault = IsDefault;
		DeleteDisallowed = deleteDisallowed;
	}

	public FullTextIndexDTO(FullTextIndex index)
		: this(index.Name, index.Description, index.StemmingEnabled, index.isDefault, index.DeleteDisallowed)
	{
	}
}
