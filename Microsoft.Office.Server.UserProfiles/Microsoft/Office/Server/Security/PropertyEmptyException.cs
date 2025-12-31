using System.Runtime.Serialization;
using Microsoft.Office.Server.UserProfiles;

namespace Microsoft.Office.Server.Security;

internal class PropertyEmptyException : UserProfileException
{
	public string QueryPropertyName { get; set; }

	public PropertyEmptyException(string queryPropertyName)
	{
		QueryPropertyName = queryPropertyName;
	}

	protected PropertyEmptyException(SerializationInfo serializationInfo, StreamingContext streamingContext)
		: base(serializationInfo, streamingContext)
	{
	}
}
