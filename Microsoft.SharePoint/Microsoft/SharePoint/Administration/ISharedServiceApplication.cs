using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ISharedServiceApplication
{
	/// <returns>Returns <see cref="T:System.Uri" />.</returns>
	Uri Uri { get; }

	/// <returns>Returns <see cref="T:System.Collections.Generic.IEnumerable`1" />.</returns>
	IEnumerable<IServiceEndpoint> Endpoints { get; }

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.IServiceEndpoint" />.</returns>
	IServiceEndpoint DefaultEndpoint { get; set; }

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	bool Shared { get; set; }

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	string DisplayName { get; }

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	string Comments { get; set; }

	/// <returns>Returns <see cref="T:System.Uri" />.</returns>
	Uri TermsOfServiceUri { get; set; }

	/// <returns>Returns <see cref="T:System.Guid" />.</returns>
	Guid ApplicationClassId { get; }

	/// <returns>Returns <see cref="T:System.Version" />.</returns>
	Version ApplicationVersion { get; }
}
