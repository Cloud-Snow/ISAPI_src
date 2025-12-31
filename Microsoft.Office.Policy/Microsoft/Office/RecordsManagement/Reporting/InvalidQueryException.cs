using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.RecordsManagement.Reporting;

/// <summary>Represents an exception that is thrown when an invalid query is constructed and passed to the query.</summary>
[Serializable]
public class InvalidQueryException : Exception
{
	internal InvalidQueryException()
	{
	}

	internal InvalidQueryException(SerializationInfo si, StreamingContext sc)
		: base(si, sc)
	{
	}

	internal InvalidQueryException(string message)
		: base(message)
	{
	}
}
