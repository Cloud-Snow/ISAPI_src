using System.Security.Permissions;
using System.Workflow.Activities;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Workflow;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public static class SPWorkflowWorkflowRoleCreator
{
	/// <param name="web"></param>
	/// <param name="perm"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.AbstractReturnType)]
	public static WorkflowRole GetWorkflowRoleForPermission(SPWeb web, SPBasePermissions perm)
	{
		return new SPWorkflowRoleProvider(web, perm, SPWorkflowRoleProviderType.BasePermission);
	}

	/// <param name="list"></param>
	/// <param name="perm"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.AbstractReturnType)]
	public static WorkflowRole GetWorkflowRoleForPermission(SPList list, SPBasePermissions perm)
	{
		return new SPWorkflowRoleProvider(list, perm, SPWorkflowRoleProviderType.BasePermission);
	}

	/// <param name="item"></param>
	/// <param name="perm"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.AbstractReturnType)]
	public static WorkflowRole GetWorkflowRoleForPermission(SPListItem item, SPBasePermissions perm)
	{
		return new SPWorkflowRoleProvider(item, perm, SPWorkflowRoleProviderType.BasePermission);
	}

	/// <param name="web"></param>
	/// <param name="Name"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.AbstractReturnType)]
	public static WorkflowRole GetWorkflowRoleForGroups(SPWeb web, string Name)
	{
		return new SPWorkflowRoleProvider(web, Name, SPWorkflowRoleProviderType.Group);
	}
}
