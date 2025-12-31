using System;
using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Client;

[Serializable]
public sealed class InvalidQueryExpressionException : ClientRequestException
{
	public InvalidQueryExpressionException()
		: base(Resources.GetString("NotSupportedQueryExpression"))
	{
	}

	public InvalidQueryExpressionException(string message)
		: base(message)
	{
	}

	public InvalidQueryExpressionException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	private InvalidQueryExpressionException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
