using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.Query.Pipeline;

[Serializable]
public sealed class SearchObjectDependencyException : SearchObjectException
{
	internal SearchObjectDependencyException(Microsoft.Office.Server.Search.LocStringId messageId)
		: base(messageId)
	{
	}

	internal SearchObjectDependencyException()
		: base(Microsoft.Office.Server.Search.LocStringId.SearchObjectDependencyException)
	{
	}

	private SearchObjectDependencyException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
