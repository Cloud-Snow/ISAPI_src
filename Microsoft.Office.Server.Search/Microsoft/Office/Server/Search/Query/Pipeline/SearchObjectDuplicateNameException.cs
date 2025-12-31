using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.Query.Pipeline;

[Serializable]
public sealed class SearchObjectDuplicateNameException : SearchObjectException
{
	internal SearchObjectDuplicateNameException(Microsoft.Office.Server.Search.LocStringId messageId)
		: base(messageId)
	{
	}

	internal SearchObjectDuplicateNameException()
		: base(Microsoft.Office.Server.Search.LocStringId.SearchObjectDuplicateNameException)
	{
	}

	private SearchObjectDuplicateNameException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
