using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Workflow;

/// <summary>Represents the filter criteria to apply to a workflow or workflow task collections, such as to whom the workflow is assigned, and the workflow state.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPWorkflowFilter
{
	private SPWorkflowAssignedToFilter m_filterAssignedTo;

	private SPWorkflowState m_inclusiveFilterStates = SPWorkflowState.All;

	private SPWorkflowState m_exclusiveFilterStates;

	/// <summary>Gets or sets the assigned-to criteria to be used to include workflows or workflow task in the collection results set.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Workflow.SPWorkflowAssignedToFilter" /> object that represents the assigned-to criteria.</returns>
	public SPWorkflowAssignedToFilter AssignedTo
	{
		get
		{
			return m_filterAssignedTo;
		}
		set
		{
			m_filterAssignedTo = value;
		}
	}

	/// <summary>Gets or sets the workflow state criteria to be used to include workflows or workflow task in the collection results set.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Workflow.SPWorkflowState" /> object that represent the workflow state criteria.</returns>
	public SPWorkflowState InclusiveFilterStates
	{
		get
		{
			return m_inclusiveFilterStates;
		}
		set
		{
			m_inclusiveFilterStates = value;
		}
	}

	/// <summary>Gets or sets the workflow state criteria to be used to exclude workflows or workflow task from the collection results set.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Workflow.SPWorkflowState" /> object that represent the workflow state criteria.</returns>
	public SPWorkflowState ExclusiveFilterStates
	{
		get
		{
			return m_exclusiveFilterStates;
		}
		set
		{
			m_exclusiveFilterStates = value;
		}
	}

	public SPWorkflowFilter()
	{
	}

	/// <param name="filterAssignedTo"></param>
	public SPWorkflowFilter(SPWorkflowAssignedToFilter filterAssignedTo)
	{
		m_filterAssignedTo = filterAssignedTo;
	}

	/// <param name="inclusiveFilterStates"></param>
	/// <param name="exclusiveFilterStates"></param>
	public SPWorkflowFilter(SPWorkflowState inclusiveFilterStates, SPWorkflowState exclusiveFilterStates)
	{
		m_inclusiveFilterStates = inclusiveFilterStates;
		m_exclusiveFilterStates = exclusiveFilterStates;
	}

	/// <param name="inclusiveFilterStates"></param>
	/// <param name="exclusiveFilterStates"></param>
	/// <param name="filterAssignedTo"></param>
	public SPWorkflowFilter(SPWorkflowState inclusiveFilterStates, SPWorkflowState exclusiveFilterStates, SPWorkflowAssignedToFilter filterAssignedTo)
	{
		m_filterAssignedTo = filterAssignedTo;
		m_inclusiveFilterStates = inclusiveFilterStates;
		m_exclusiveFilterStates = exclusiveFilterStates;
	}
}
