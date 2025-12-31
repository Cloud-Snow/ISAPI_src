namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the supported types of colleagues in a user profile.</summary>
public enum ColleagueGroupType
{
	/// <summary>Indicates that the colleague was added by the user.</summary>
	UserSpecified = 0,
	/// <summary>Indicates that the colleague is in the same organization as the user.</summary>
	General = 2,
	/// <summary>Indicates that the colleague is a user's peer.</summary>
	Peer = 5
}
