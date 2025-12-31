using System;
using System.Runtime.Serialization;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.UserProfiles;

[Serializable]
internal class SPS2SAppContextException : SPException
{
	protected SPS2SAppContextException(SerializationInfo serializationInfo, StreamingContext streamingContext)
		: base(serializationInfo, streamingContext)
	{
	}

	public SPS2SAppContextException(string errorMessage)
		: base(errorMessage)
	{
	}

	public SPS2SAppContextException(string errorMessage, Exception innerEx)
		: base(errorMessage, innerEx)
	{
	}
}
