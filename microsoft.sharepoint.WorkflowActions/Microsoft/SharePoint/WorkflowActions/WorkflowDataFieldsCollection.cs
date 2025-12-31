using System;
using System.Collections.ObjectModel;
using System.Workflow.ComponentModel;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Stores a collection WorkflowDataField objects.</summary>
public class WorkflowDataFieldsCollection : KeyedCollection<string, WorkflowDataField>
{
	private Activity ownerActivity = null;

	/// <summary>Initializes a new instance of the WorkflowDataFieldsCollection class.</summary>
	/// <param name="ownerActivity">The workflow activity that uses this collection.</param>
	public WorkflowDataFieldsCollection(Activity ownerActivity)
	{
		if (ownerActivity == null)
		{
			throw new ArgumentNullException("ownerActivity");
		}
		this.ownerActivity = ownerActivity;
	}

	/// <summary>Gets the key value for a specified form.</summary>
	/// <returns>The key value for a specified item.</returns>
	/// <param name="key">The key that corresponds to the WorkflowDataField. </param>
	public WorkflowDataField GetItem(string key)
	{
		return base[key];
	}

	/// <summary>Gets the key value for a specified WorkflowDataField item.</summary>
	/// <returns>The key or identifier that is associated with the specified WorkflowDataField.</returns>
	/// <param name="item">A WorkflowDataField item.</param>
	protected override string GetKeyForItem(WorkflowDataField item)
	{
		return item.Name;
	}
}
