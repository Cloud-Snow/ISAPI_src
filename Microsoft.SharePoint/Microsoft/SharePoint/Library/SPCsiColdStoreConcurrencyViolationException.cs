using System;
using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Library;

[Serializable]
internal class SPCsiColdStoreConcurrencyViolationException : SPException
{
	public SPCsiColdStoreConcurrencyViolationException()
	{
	}

	public SPCsiColdStoreConcurrencyViolationException(string s)
		: base(s)
	{
	}

	protected SPCsiColdStoreConcurrencyViolationException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
