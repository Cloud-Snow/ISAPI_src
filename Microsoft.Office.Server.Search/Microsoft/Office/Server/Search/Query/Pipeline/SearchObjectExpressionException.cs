using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.Query.Pipeline;

[Serializable]
public sealed class SearchObjectExpressionException : SearchObjectException
{
	internal SearchObjectExpressionException(Microsoft.Office.Server.Search.LocStringId messageId)
		: base(messageId)
	{
	}

	internal SearchObjectExpressionException()
		: base(Microsoft.Office.Server.Search.LocStringId.SearchObjectExpressionCompileException)
	{
	}

	private SearchObjectExpressionException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
