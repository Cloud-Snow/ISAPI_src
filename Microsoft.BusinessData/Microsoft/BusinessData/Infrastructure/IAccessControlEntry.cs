namespace Microsoft.BusinessData.Infrastructure;

/// <summary>Represents an interface for an Access Control Entry (ACE). ACEs represent collections of rights for a particular user, and are bundled up in collections called Access Control Lists (ACLs) that are attached to securable metadata objects.</summary>
public interface IAccessControlEntry
{
	/// <summary>Gets the programmatic name of the security principal.</summary>
	/// <returns>The programmatic name of the security principal.</returns>
	string IdentityName { get; }

	/// <summary>Gets the display name of the user, group, site, or service account in the access control entry.</summary>
	/// <returns>A string that represents the display name.</returns>
	string DisplayName { get; }

	/// <summary>Gets the collection of rights assigned with the security principal.</summary>
	/// <returns>The collection of rights.</returns>
	BdcRights Rights { get; }
}
