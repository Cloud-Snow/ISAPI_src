using System;

namespace Microsoft.Office.Server.ApplicationRegistry.Infrastructure;

/// <summary>Represents a right that the administrator or someone with Manage Permissions right can set on a Business Data Catalog application and its Individually Securable metadata objects.</summary>
[Flags]
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
public enum BdcRights : ulong
{
	/// <summary>Does not allow the user to execute, edit, or set permissions on the object. However, the user can still view the application and entities in the UI.</summary>
	None = 0uL,
	/// <summary>Execute the MethodInstance object via various run-time API calls.</summary>
	Execute = 1uL,
	/// <summary>Update, delete, or create child objects; add, remove, or clear properties; add, remove, or clear localized display names.</summary>
	Edit = 2uL,
	/// <summary>Set or copy permissions to child objects. This is the most powerful right. Having this right means you can give yourself or anyone else any other right. This is like the admin right.</summary>
	SetPermissions = 4uL,
	/// <summary>This right has been deprecated in the Business Data Catalog.</summary>
	UseInBusinessDataInLists = 8uL,
	/// <summary>Use the entities in Business Data client features such as Business Data Web Parts and Business Data Lists.</summary>
	SelectableInClients = 0x10uL
}
