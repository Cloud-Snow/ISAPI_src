using System;

namespace Microsoft.SharePoint.Client;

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
}
