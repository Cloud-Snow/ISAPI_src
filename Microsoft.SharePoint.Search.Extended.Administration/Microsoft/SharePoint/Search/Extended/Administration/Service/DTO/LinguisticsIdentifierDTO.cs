using System.Runtime.Serialization;
using Microsoft.SharePoint.Search.Extended.Administration.Linguistics;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class LinguisticsIdentifierDTO
{
	[DataMember]
	public string Name;

	[DataMember]
	public Language Language;

	public LinguisticsIdentifierDTO(string name, Language language)
	{
		Name = name;
		Language = language;
	}

	public override bool Equals(object obj)
	{
		if (object.ReferenceEquals(null, obj))
		{
			return false;
		}
		if (object.ReferenceEquals(this, obj))
		{
			return true;
		}
		if (obj.GetType() != typeof(LinguisticsIdentifierDTO))
		{
			return false;
		}
		return Equals((LinguisticsIdentifierDTO)obj);
	}

	public bool Equals(LinguisticsIdentifierDTO obj)
	{
		if (object.ReferenceEquals(null, obj))
		{
			return false;
		}
		if (object.ReferenceEquals(this, obj))
		{
			return true;
		}
		if (object.Equals(obj.Name, Name))
		{
			return object.Equals(obj.Language, Language);
		}
		return false;
	}

	public override int GetHashCode()
	{
		return (((Name != null) ? Name.GetHashCode() : 0) * 397) ^ Language.GetHashCode();
	}
}
