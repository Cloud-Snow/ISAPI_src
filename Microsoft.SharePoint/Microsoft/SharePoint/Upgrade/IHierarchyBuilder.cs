using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Provides an interface that encapsulates a hierarchy builder delegate.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IHierarchyBuilder
{
	/// <summary>Gets a Boolean value that indicates whether this hierarchy builder is applicable to the current object.</summary>
	/// <returns>true if the hierarchy builder is applicable to the object; otherwise, false.</returns>
	bool IsApplicable { get; }

	/// <summary>Adds next-level objects to the server farm hierarchy.</summary>
	void AddNextLevelObjects();
}
