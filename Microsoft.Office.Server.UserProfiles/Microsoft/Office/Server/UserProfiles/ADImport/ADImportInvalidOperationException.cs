using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.UserProfiles.ADImport;

[Serializable]
public class ADImportInvalidOperationException : InvalidOperationException
{
	public ADImportInvalidOperationException()
	{
	}

	public ADImportInvalidOperationException(string message)
		: base(message)
	{
	}

	public ADImportInvalidOperationException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	protected ADImportInvalidOperationException(SerializationInfo s, StreamingContext c)
		: base(s, c)
	{
	}
}
