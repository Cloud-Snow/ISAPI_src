using System.Security.Permissions;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.InformationPolicy;

/// <summary>Specifies the interface that a class must implement to act as a policy feature.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IPolicyFeature
{
	/// <summary>Updates the policy feature state appropriately when the Microsoft Office SharePoint Server 2007 Central Administration settings for the policy feature change.</summary>
	/// <param name="feature">Updated policy feature.</param>
	void OnGlobalCustomDataChange(PolicyFeature feature);

	/// <summary>Called by the policy infrastructure when the custom data (for example, the Expiration policy feature) for a policy feature changes. Third-party developers who implement this method can decide whether or to perform an action when the custom data for a policy feature changes.</summary>
	/// <param name="policyItem">Updated policy item.</param>
	/// <param name="ct">Content type to which this policy applies.</param>
	void OnCustomDataChange(PolicyItem policyItem, SPContentType ct);

	/// <summary>Returns a Boolean value that specifies whether Microsoft Office SharePoint Server 2007 continues to process the remaining list items. </summary>
	/// <returns>If a policy feature returns true, Office SharePoint Server 2007 continues to process the remaining list items. If a policy feature returns false, Office SharePoint Server 2007 does not process the remaining items.</returns>
	/// <param name="site">Site collection to which the information policy belongs.</param>
	/// <param name="policyItem">Updated policy item.</param>
	/// <param name="listItem">List item to which the policy applies.</param>
	bool ProcessListItem(SPSite site, PolicyItem policyItem, SPListItem listItem);

	/// <summary>Returns a Boolean value that specifies whether or not Microsoft Office SharePoint Server 2007 continues to process the remaining list items. </summary>
	/// <returns>If a policy feature returns true, Microsoft Office SharePoint Server 2007 continues to process the remaining list items. If a policy feature returns false, Office SharePoint Server 2007 does not process the remaining items.</returns>
	/// <param name="site">The site collection to which the policy belongs.</param>
	/// <param name="listItem">The list item to which the policy no longer applies.</param>
	bool ProcessListItemOnRemove(SPSite site, SPListItem listItem);

	/// <summary>Performs any required initiation work, such as adding specific columns to the content type, or registering for events when a policy item is added to a policy.</summary>
	/// <param name="ct">Content type to which the policy applies.</param>
	void Register(SPContentType ct);

	/// <summary>Performs any needed cleanup work when a policy item is removed from a policy.</summary>
	/// <param name="ct">Content type to which the policy applies.</param>
	void UnRegister(SPContentType ct);
}
