namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Contains string constants that represent the possible types of <see cref="T:Microsoft.Office.Server.ActivityFeed.Entity" /> objects.</summary>
public class EntityTypeIds
{
	/// <summary>Specifies an activity feed entity that is a user.</summary>
	public const string User = "user";

	/// <summary>Specifies an activity feed entity that is an organization.</summary>
	public const string Organization = "organization";

	/// <summary>Specifies an activity feed entity that is a group.</summary>
	public const string Group = "group";

	/// <summary>Specifies an activity feed entity that is a member.</summary>
	public const string Member = "member";

	/// <summary>Specifies an activity feed entity that is a contact.</summary>
	public const string Contact = "contact";

	internal const byte User_TinyInt = 1;

	internal const byte Organization_TinyInt = 2;

	internal const byte Group_TinyInt = 3;

	internal const byte Member_TinyInt = 4;

	internal const byte Contact_TinyInt = 5;

	/// <summary>Creates an instance of EntityTypeIds.</summary>
	public EntityTypeIds()
	{
	}
}
