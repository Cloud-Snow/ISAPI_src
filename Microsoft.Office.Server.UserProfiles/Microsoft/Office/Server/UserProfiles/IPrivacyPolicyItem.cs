using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Specifies the interface that a class must implement to get information about the privacy policy of an item.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IPrivacyPolicyItem
{
	/// <summary>Gets the display name of the privacy policy item.</summary>
	/// <returns>The display name of the privacy policy item.</returns>
	string DisplayName { get; }

	/// <summary>Gets or sets the privacy policy.</summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyPolicy" /> object.</returns>
	PrivacyPolicy PrivacyPolicy { get; set; }

	/// <summary>Gets and sets the default privacy policy for the privacy policy item.</summary>
	/// <returns>The default privacy policy for the privacy policy item.</returns>
	Privacy DefaultPrivacy { get; set; }

	/// <summary>Returns a Boolean value that specifies whether a user can change the privacy level to a level that is different than the default privacy policy level.</summary>
	/// <returns>If a user can change the privacy level to a level that is different than the default privacy policy level, true; otherwise, false.</returns>
	bool UserOverridePrivacy { get; set; }

	/// <summary>Returns a Boolean value that specifies whether a privacy policy for an item is allowed to be overridden.</summary>
	/// <returns>If a policy item is allowed be overridden, true; otherwise, false.</returns>
	bool AllowPolicyOverride { get; }

	/// <summary>Commits changes made to a privacy policy item.</summary>
	void Commit();
}
