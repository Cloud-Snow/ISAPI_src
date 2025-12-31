using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.EmailIntegration;

/// <summary>Provides methods for managing Active Directory e-mail distribution groups and their membership. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IEmailHelperService
{
	/// <summary>Requests the creation of a new contact from the specified name and data. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.EmailIntegration.RequestStatus" /> value that reports the outcome of the operation. </returns>
	/// <param name="Alias">The e-mail alias for the contact.</param>
	/// <param name="FirstName">The first name of the contact.</param>
	/// <param name="LastName">The last name of the contact.</param>
	/// <param name="ForwardingEmail">The e-mail address of the contact. </param>
	/// <param name="Flags">A value indicating whether unauthenticated e-mail that is addressed to the contact is deleted by Microsoft Exchange or sent to the contact. </param>
	RequestStatus CreateContact(string Alias, string FirstName, string LastName, string ForwardingEmail, ContactFlags Flags);

	/// <summary>Requests the deletion of a contact from the Active Directory container. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.EmailIntegration.RequestStatus" /> value that reports the outcome of the operation. </returns>
	/// <param name="Alias">The e-mail alias of the contact that is deleted.</param>
	RequestStatus DeleteContact(string Alias);

	/// <summary>Requests a change in information about a contact. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.EmailIntegration.RequestStatus" /> value that reports the outcome of the operation. </returns>
	/// <param name="OldAlias">The current e-mail alias of the contact.</param>
	/// <param name="NewAlias">The e-mail alias that the contact is to have hereafter. It can be the same as <paramref name="OldAlias" />.</param>
	/// <param name="FirstName">The first name of the contact.</param>
	/// <param name="LastName">The last name of the contact.</param>
	/// <param name="ForwardingEmail">The e-mail address of the contact.</param>
	/// <param name="Flags">A value indicating whether unauthenticated e-mail that is addressed to the contact is deleted by Microsoft Exchange or sent to the contact. </param>
	RequestStatus ModifyContact(string OldAlias, string NewAlias, string FirstName, string LastName, string ForwardingEmail, ContactFlags Flags);

	/// <summary>Requests the creation of a new e-mail distribution list from the specified data. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.EmailIntegration.RequestResponse" /> value that provides information about the request. </returns>
	/// <param name="Alias">The e-mail alias of the group.</param>
	/// <param name="Name">The user-friendly name of the group.</param>
	/// <param name="Description">A description of the group.</param>
	/// <param name="ContactCN">The manager of the group, who is added as a member. </param>
	/// <param name="Info">An object containing information about the person who wants to create the group and his or her reasons.</param>
	/// <param name="Flags">A value indicating whether unauthenticated e-mail that is addressed to the group is deleted by Microsoft Exchange or sent to the group. </param>
	RequestResponse CreateDistributionGroup(string Alias, string Name, string Description, string ContactCN, RequestInfo Info, DistributionGroupFlags Flags);

	/// <summary>Requests the deletion of an e-mail distribution group. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.EmailIntegration.RequestResponse" /> value that provides information about the request including its current status. </returns>
	/// <param name="Alias">The e-mail alias of the distribution list that is deleted.</param>
	/// <param name="Info">An object containing information about the person who wants to delete the group and his or her reasons.</param>
	RequestResponse DeleteDistributionGroup(string Alias, RequestInfo Info);

	/// <summary>Request a change in the alias for an e-mail distribution group. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.EmailIntegration.RequestResponse" /> value that provides information about the request that includes the current status of the request. </returns>
	/// <param name="OldAlias">The current e-mail alias of the group.</param>
	/// <param name="NewAlias">The e-mail alias that the group is to have hereafter. </param>
	/// <param name="Info">An object containing information about the person who wants to change the alias of the group and his or her reasons.</param>
	RequestResponse RenameDistributionGroup(string OldAlias, string NewAlias, RequestInfo Info);

	/// <summary>Requests a change in the stored information about an e-mail distribution group. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.EmailIntegration.RequestResponse" /> value that provides information about the request that includes the current status of the request. </returns>
	/// <param name="Alias">The e-mail alias of the group.</param>
	/// <param name="Name">The user-friendly name of the group. (This can be the same as the existing value or changed.)</param>
	/// <param name="Description">A description of the group. Can be the same as the existing value or changed.</param>
	/// <param name="ContactCN">The manager of the group. (This can be the same as the existing value or changed.)</param>
	/// <param name="Info">An object containing information about the person who wants to change the information about the group and his or her reasons.</param>
	/// <param name="Flags">A value indicating whether unauthenticated e-mail that is addressed to the group is deleted by Microsoft Exchange or sent to the group. (This can be the same as the existing value or changed.)</param>
	RequestResponse ModifyDistributionGroup(string Alias, string Name, string Description, string ContactCN, RequestInfo Info, DistributionGroupFlags Flags);

	/// <summary>Request updated information about a previous request. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.EmailIntegration.RequestResponse" /> value that provides information about the request including its current status. </returns>
	/// <param name="JobId">The ID returned in the <see cref="T:Microsoft.SharePoint.EmailIntegration.RequestResponse" /> object by the original request.</param>
	RequestResponse GetJobStatus(int JobId);

	/// <summary>Requests the addition and removal of users from the specified e-mail distribution group. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.EmailIntegration.RequestStatus" /> value that reports the outcome of the operation. </returns>
	/// <param name="Alias">The name of the distribution group.</param>
	/// <param name="AddNt4NameList">The users, identified by their Active Directory names, that are added to the group.</param>
	/// <param name="DeleteNt4NameList">The users, identified by their Active Directory names, that are removed from the group.</param>
	/// <param name="DeleteAllCurrentMembers">A value indicating whether all members are removed from the group before the users in <paramref name="AddNt4NameList" /> are added.</param>
	RequestStatus ChangeUsersMembershipInDistributionGroup(string Alias, string[] AddNt4NameList, string[] DeleteNt4NameList, bool DeleteAllCurrentMembers);

	/// <summary>Requests the addition and removal of contacts from the specified e-mail distribution group. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.EmailIntegration.RequestStatus" /> value that reports the outcome of the operation. </returns>
	/// <param name="Alias">The name of the distribution group.</param>
	/// <param name="AddListForContacts">The aliases of the contacts that are added to the group.</param>
	/// <param name="DeleteListForContacts">The aliases of the contacts that are removed from the group.</param>
	/// <param name="DeleteAllCurrentMembers">A value indicating whether all members are removed from the group before the contacts in <paramref name="AddListForContacts" /> are added.</param>
	RequestStatus ChangeContactsMembershipInDistributionGroup(string Alias, string[] AddListForContacts, string[] DeleteListForContacts, bool DeleteAllCurrentMembers);
}
