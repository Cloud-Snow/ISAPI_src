using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.Query.Pipeline;

[Serializable]
public sealed class MaximumQueryRulesExceededException : SearchObjectException
{
	internal MaximumQueryRulesExceededException(Microsoft.Office.Server.Search.LocStringId messageId)
		: base(messageId)
	{
	}

	internal MaximumQueryRulesExceededException()
		: base(Microsoft.Office.Server.Search.LocStringId.MaximumQueryRulesExceededException)
	{
	}

	private MaximumQueryRulesExceededException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
