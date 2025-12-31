using System;
using System.Globalization;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Internal.Resources;

namespace Microsoft.Office.Server.Security;

[Serializable]
internal class UserProfileIdentityClaimsMappedToMultipleUsersException : Exception
{
	private const int responseCode = 401;

	public UserProfileIdentityClaimsMappedToMultipleUsersException()
		: this(null)
	{
	}

	public UserProfileIdentityClaimsMappedToMultipleUsersException(Exception innerException)
		: base(string.Format(CultureInfo.InvariantCulture, "3001003;reason={0}", new object[1] { StringResourceManager.GetString(LocStringId.ErrorMoreThanOneUserMapped) }), innerException)
	{
	}

	protected UserProfileIdentityClaimsMappedToMultipleUsersException(SerializationInfo serializationInfo, StreamingContext streamingContext)
		: base(serializationInfo, streamingContext)
	{
	}
}
