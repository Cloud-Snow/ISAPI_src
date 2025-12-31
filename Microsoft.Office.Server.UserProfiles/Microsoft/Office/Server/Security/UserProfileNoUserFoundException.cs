using System;
using System.Globalization;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;

namespace Microsoft.Office.Server.Security;

[Serializable]
internal class UserProfileNoUserFoundException : UserProfileException
{
	private const int responseCode = 401;

	public UserProfileNoUserFoundException()
		: this(null)
	{
	}

	public UserProfileNoUserFoundException(Exception innerException)
		: base(string.Format(CultureInfo.InvariantCulture, "3001002;reason={0}", new object[1] { StringResourceManager.GetString(LocStringId.ErrorNoUsersMapped) }), innerException)
	{
	}

	protected UserProfileNoUserFoundException(SerializationInfo serializationInfo, StreamingContext streamingContext)
		: base(serializationInfo, streamingContext)
	{
	}
}
