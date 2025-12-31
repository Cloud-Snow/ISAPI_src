using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.UserProfiles;

[Serializable]
public class SuggestedPeopleUpdateException : Exception
{
	public SuggestedPeopleUpdateException()
	{
	}

	public SuggestedPeopleUpdateException(string message)
		: base(message)
	{
	}

	public SuggestedPeopleUpdateException(string message, Exception inner)
		: base(message, inner)
	{
	}

	protected SuggestedPeopleUpdateException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
