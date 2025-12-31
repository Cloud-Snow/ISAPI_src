using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.RecordsManagement.Reporting;

/// <summary>Represents an exception that is thrown when one or more invalid parameters are passed to the report.</summary>
[Serializable]
public class InvalidParametersException : Exception
{
	internal InvalidParametersException()
	{
	}

	internal InvalidParametersException(SerializationInfo si, StreamingContext sc)
		: base(si, sc)
	{
	}

	internal InvalidParametersException(string message)
		: base(message)
	{
	}
}
