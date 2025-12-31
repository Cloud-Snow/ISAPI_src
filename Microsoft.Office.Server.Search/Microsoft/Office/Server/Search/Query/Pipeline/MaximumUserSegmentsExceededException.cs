using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.Query.Pipeline;

[Serializable]
public sealed class MaximumUserSegmentsExceededException : SearchObjectException
{
	internal MaximumUserSegmentsExceededException(Microsoft.Office.Server.Search.LocStringId messageId)
		: base(messageId)
	{
	}

	internal MaximumUserSegmentsExceededException()
		: base(Microsoft.Office.Server.Search.LocStringId.MaximumUserSegmentsExceededException)
	{
	}

	private MaximumUserSegmentsExceededException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
