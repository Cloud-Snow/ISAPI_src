using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.Query.Pipeline;

[Serializable]
public sealed class SearchObjectDatabaseException : SearchObjectException
{
	internal SearchObjectDatabaseException(Microsoft.Office.Server.Search.LocStringId messageId)
		: base(messageId)
	{
	}

	internal SearchObjectDatabaseException()
		: base(Microsoft.Office.Server.Search.LocStringId.SearchObjectDatabaseException)
	{
	}

	private SearchObjectDatabaseException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
