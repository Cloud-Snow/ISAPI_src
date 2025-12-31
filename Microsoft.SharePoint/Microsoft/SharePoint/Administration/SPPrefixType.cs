using System;

namespace Microsoft.SharePoint.Administration;

/// <summary>Specifies which part of a URL namespace that is used in this Web application belongs to Windows SharePoint Services.</summary>
public enum SPPrefixType
{
	/// <summary>Specifies that a path-based site collection can be created at this specific URL path.</summary>
	ExplicitInclusion = 0,
	Explicit = 0,
	/// <summary>Specifies that multiple path-based site collections can be created under this URL path.</summary>
	WildcardInclusion = 1,
	Wildcard = 1,
	/// <summary>This enumeration member is obsolete in Windows SharePoint Services 3.0 because it is no longer necessary to tell Windows SharePoint Services which URL paths should not be handled by Windows SharePoint Services. When the IIS worker process that serves the Web application is started, it scans the IIS home directory of the Web application looking for files, folders, and virtual directories. Those that it finds are automatically excluded, and are not listed in the <see cref="T:Microsoft.SharePoint.Administration.SPPrefixCollection" /> object associated with the Web application. This member generates a compiler warning, no operation is performed, and no exception is thrown. </summary>
	[Obsolete("Exclusions are no longer necessary.  SharePoint will detect existing files and virtual directories in the same IIS Web Site and allow them to be served by IIS.", false)]
	Exclusion = 2
}
