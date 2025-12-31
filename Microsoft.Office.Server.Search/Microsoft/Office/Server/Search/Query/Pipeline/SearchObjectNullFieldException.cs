using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.Query.Pipeline;

[Serializable]
public sealed class SearchObjectNullFieldException : SearchObjectException
{
	internal SearchObjectNullFieldException(Microsoft.Office.Server.Search.LocStringId messageId)
		: base(messageId)
	{
	}

	internal SearchObjectNullFieldException()
		: base(Microsoft.Office.Server.Search.LocStringId.SearchObjectNullFieldException)
	{
	}

	private SearchObjectNullFieldException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
