using System.Workflow.ComponentModel.Compiler;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Provides the <see cref="T:Microsoft.SharePoint.WorkflowActions.AddToArrayListActivity" /> class with a validator that can be used to check for and prevent invalid input values and also to prevent potential unhandled exceptions.</summary>
public sealed class AddToArrayListActivityValidator : ActivityValidator
{
	/// <summary>Verifies that the specified activity is valid.</summary>
	/// <returns>A ValidationErrorCollection object that contains a collection of ValidationError objects. Any errors or warnings encountered during the validation of the workflow activity will be stored in the collection.</returns>
	/// <param name="manager">A ValidationManager object that contains contextual information such as property validation, parent and child activity relationships, and so on.</param>
	/// <param name="obj">The workflow activity that must be validated.</param>
	public override ValidationErrorCollection Validate(ValidationManager manager, object obj)
	{
		return base.Validate(manager, obj);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WorkflowActions.AddToArrayListActivityValidator" /> class.</summary>
	public AddToArrayListActivityValidator()
	{
	}
}
