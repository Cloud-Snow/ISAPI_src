using System;
using System.IO;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.UserProfiles.ADImport;

[Serializable]
public class ADImportBatchAbortException : IOException
{
	public ADImportBatchAbortException()
	{
	}

	public ADImportBatchAbortException(string message)
		: base(message)
	{
	}

	public ADImportBatchAbortException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	protected ADImportBatchAbortException(SerializationInfo s, StreamingContext c)
		: base(s, c)
	{
	}
}
