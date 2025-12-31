using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Provides an interface for the assembly manifest used during the upgrade process.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IAssemblyManifest
{
	/// <summary>Gets the list of delegate types in the assembly. </summary>
	/// <returns>A System.Collections.IList interface that represents the collection of delegate types. </returns>
	IList<Type> Delegates { get; }
}
