using System;
using System.Globalization;
using Microsoft.Office.Server.Internal.Resources;

namespace Microsoft.Office.Server.UserProfiles;

internal sealed class UserProfileError : IEquatable<Microsoft.Office.Server.UserProfiles.UserProfileError>
{
	public static readonly Microsoft.Office.Server.UserProfiles.UserProfileError UserNotFoundInDatabase = new Microsoft.Office.Server.UserProfiles.UserProfileError(1000, StringResourceManager.GetString("Exception_UserProfile_cs10"));

	public static readonly Microsoft.Office.Server.UserProfiles.UserProfileError FailedToLookupDirectoryIds = new Microsoft.Office.Server.UserProfiles.UserProfileError(1001, "Failed to look up Directory Ids");

	public static readonly Microsoft.Office.Server.UserProfiles.UserProfileError DatabaseReadOnly = new Microsoft.Office.Server.UserProfiles.UserProfileError(1002, StringResourceManager.GetString("UserProfile_Exception_DbReadOnly"));

	public int Number { get; private set; }

	public string Message { get; private set; }

	private UserProfileError(int number, string message)
	{
		if (string.IsNullOrEmpty(message))
		{
			throw new ArgumentNullException("message");
		}
		Number = number;
		Message = message;
	}

	public static bool operator ==(Microsoft.Office.Server.UserProfiles.UserProfileError error1, Microsoft.Office.Server.UserProfiles.UserProfileError error2)
	{
		if (object.ReferenceEquals(error1, error2))
		{
			return true;
		}
		if ((object)error1 == null || (object)error2 == null)
		{
			return false;
		}
		return error1.Number == error2.Number;
	}

	public static bool operator !=(Microsoft.Office.Server.UserProfiles.UserProfileError error1, Microsoft.Office.Server.UserProfiles.UserProfileError error2)
	{
		return !(error1 == error2);
	}

	public bool Equals(Microsoft.Office.Server.UserProfiles.UserProfileError error)
	{
		if ((object)error == null)
		{
			return false;
		}
		return Number == error.Number;
	}

	public override bool Equals(object obj)
	{
		return Equals(obj as Microsoft.Office.Server.UserProfiles.UserProfileError);
	}

	public override int GetHashCode()
	{
		return Number.GetHashCode();
	}

	public override string ToString()
	{
		return string.Format(CultureInfo.InvariantCulture, "User Profile Error {0}: {1}", new object[2] { Number, Message });
	}
}
