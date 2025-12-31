using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.UserProfiles.ADImport;

[Serializable]
public class ADImportOverflowException : OverflowException
{
	public ADImportOverflowException()
	{
	}

	public ADImportOverflowException(string message)
		: base(message)
	{
	}

	public ADImportOverflowException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	protected ADImportOverflowException(SerializationInfo s, StreamingContext c)
		: base(s, c)
	{
	}
}
