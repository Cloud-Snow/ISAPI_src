using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Specifies flags for a redirect operation.</summary>
[Flags]
[SubsetCallableType]
public enum SPRedirectFlags
{
	/// <summary>Use default settings for the redirect.</summary>
	Default = 0,
	/// <summary>Check the redirect Uniform Resource Locator (URL).</summary>
	CheckUrl = 0,
	/// <summary>The redirect is static.</summary>
	Static = 1,
	/// <summary>The redirect is trusted.</summary>
	Trusted = 2,
	/// <summary>The redirect occurs relative to the layouts page.</summary>
	RelativeToLayoutsPage = 5,
	/// <summary>The redirect occurs relative to the localized layouts page.</summary>
	[Obsolete("Please use globalized pages in the root layouts directory instead.")]
	RelativeToLocalizedLayoutsPage = 0xD,
	/// <summary>Use the source for the redirect.</summary>
	UseSource = 0x10,
	/// <summary>Do not end the response after the redirect.</summary>
	DoNotEndResponse = 0x20,
	/// <summary>Do not encode the redirect URL.</summary>
	DoNotEncodeUrl = 0x40,
	DoNotInitWeb = 0x80,
	AttemptMDSNavigate = 0x100,
	RetainUrlHash = 0x200,
	ForceNonMDSRedirect = 0x400,
	AllowWebRelativeSource = 0x800
}
