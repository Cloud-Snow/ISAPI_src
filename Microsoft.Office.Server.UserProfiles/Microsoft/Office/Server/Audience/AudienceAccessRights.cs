namespace Microsoft.Office.Server.Audience;

/// <summary>Represents the access rights one can have on audiences.</summary>
public enum AudienceAccessRights
{
	/// <summary>Can only read the audiences. </summary>
	AUDIENCE_READONLY = 1,
	/// <summary>Can read, write, and create audiences.</summary>
	AUDIENCE_READWRITECREATE
}
