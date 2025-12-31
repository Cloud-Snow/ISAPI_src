using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the type of change made on an object.</summary>
[ClientCallableType(ServerTypeId = "E15DA516-AA90-4d9e-B472-FC28ED193A9D")]
[Flags]
public enum ChangeTypes
{
	/// <summary>Indicates that no change was made to an object in the user profile store.</summary>
	None = 0,
	/// <summary>Indicates that an object was added to the user profile store.</summary>
	Add = 1,
	/// <summary>Indicates that an object was modified in the user profile store.</summary>
	Modify = 2,
	/// <summary>Indicates that an object was deleted from the user profile store.</summary>
	[ClientCallable(Name = "Remove")]
	Delete = 4,
	/// <summary>Indicates that the metadata of an object was modified in the user profile store.</summary>
	Metadata = 8,
	/// <summary>Indicates that multiple operations were performed on an object in the user profile store.</summary>
	All = 0xF
}
