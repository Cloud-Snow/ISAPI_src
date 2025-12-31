using System;
using System.Globalization;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.RefinementUtilities;

[DataContract]
internal struct TermSetReference
{
	[DataMember]
	internal Guid Id;

	internal TermSetReference(Guid id)
	{
		Id = id;
	}

	public override bool Equals(object obj)
	{
		if (object.ReferenceEquals(null, obj))
		{
			return false;
		}
		if (obj.GetType() != typeof(Microsoft.Office.Server.Search.RefinementUtilities.TermSetReference))
		{
			return false;
		}
		return Equals((Microsoft.Office.Server.Search.RefinementUtilities.TermSetReference)obj);
	}

	public override int GetHashCode()
	{
		return Id.GetHashCode();
	}

	public bool Equals(Microsoft.Office.Server.Search.RefinementUtilities.TermSetReference other)
	{
		return other.Id.Equals(Id);
	}

	public override string ToString()
	{
		return string.Format(CultureInfo.InvariantCulture, "TermSetReference: {0}", new object[1] { Id });
	}
}
