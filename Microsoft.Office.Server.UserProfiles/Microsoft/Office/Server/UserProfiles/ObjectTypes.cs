using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Defines the types of objects. </summary>
[ClientCallableType(ServerTypeId = "0301B42E-D466-442b-951A-0A49FBAA9428")]
[Flags]
public enum ObjectTypes
{
	/// <summary>No object type has been specified.</summary>
	None = 0,
	/// <summary>The type of object is a single value property.</summary>
	SingleValueProperty = 1,
	/// <summary>The type of object is a multiple value property.</summary>
	MultiValueProperty = 2,
	/// <summary>The type of object is an anniversary.</summary>
	Anniversary = 4,
	/// <summary>The type of object is a distribution list (DL) membership.</summary>
	DLMembership = 8,
	/// <summary>The type of object is a site membership.</summary>
	SiteMembership = 0x10,
	/// <summary>The type of object is a quick link.</summary>
	QuickLink = 0x20,
	/// <summary>The type of object is a colleague.</summary>
	Colleague = 0x40,
	/// <summary>The type of object is a personalization site.</summary>
	PersonalizationSite = 0x80,
	/// <summary>The type of object is a profile of a user.</summary>
	UserProfile = 0x100,
	/// <summary>The type of object is a Web log.</summary>
	WebLog = 0x200,
	/// <summary />
	Custom = 0x400,
	/// <summary />
	[Obsolete("This enum value is no longer supported.")]
	OrganizationProfile = 0x800,
	/// <summary />
	[Obsolete("This enum value is no longer supported.")]
	OrganizationMembership = 0x1000,
	/// <summary>All types of objects.</summary>
	All = 0x1FFF
}
