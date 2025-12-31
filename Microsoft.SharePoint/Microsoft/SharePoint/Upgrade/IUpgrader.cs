using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Provides an interface that encapsulates an upgrader delegate.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IUpgrader
{
	/// <summary>Gets a Boolean value that indicates whether the upgrader is applicable to the current object.</summary>
	/// <returns>true if the upgrader is applicable to the object; otherwise, false.</returns>
	bool IsApplicable { get; }

	bool ContinueOnFailure { get; }

	/// <summary>Gets a Boolean value that indicates whether upgrade can be performed.</summary>
	/// <returns>true if upgrade can be performed; otherwise, false.</returns>
	bool CanUpgrade { get; }

	/// <summary>Gets or sets a Boolean value that specifies whether the current object needs to be upgraded.</summary>
	/// <returns>true if the object needs to be upgraded; otherwise, false.</returns>
	bool NeedsUpgrade { get; set; }

	/// <summary>Runs tasks before the current upgrade sequence starts.</summary>
	void PreUpgrade();

	/// <summary>Executes the upgrade.</summary>
	void Upgrade();

	/// <summary>Runs tasks after the current upgrade sequence completes.</summary>
	void PostUpgrade();

	/// <summary>Performs the operation to finalize upgrade in a gradual version-to-version upgrade. </summary>
	void FinalizeUpgrade();
}
