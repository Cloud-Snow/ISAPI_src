using System.Collections;
using System.Workflow.ComponentModel.Compiler;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Provides the <see cref="T:Microsoft.SharePoint.WorkflowActions.LookupActivity" /> class with a validator that can be used to check for and prevent invalid input values and also to prevent potential unhandled exceptions.</summary>
public sealed class LookupActivityValidator : ActivityValidator
{
	/// <summary>Verifies that the specified activity is valid.</summary>
	/// <returns>A ValidationErrorCollection object that contains a collection of ValidationError objects. Any errors or warnings encountered during the validation of the workflow activity are stored in the collection.</returns>
	/// <param name="manager">A ValidationManager object that contains contextual information such as property validation, parent and child activity relationships, and so on.</param>
	/// <param name="obj">The workflow activity that must be validated.</param>
	public override ValidationErrorCollection Validate(ValidationManager manager, object obj)
	{
		ArrayList arrayList = new ArrayList(new string[9] { "LookupUser", "LookupDateTime", "LookupString", "LookupInt", "LookupDouble", "LookupBool", "WILookupUser", "WILookupString", "WILookupDatetime" });
		ValidationErrorCollection validationErrorCollection = base.Validate(manager, obj);
		LookupActivity lookupActivity = obj as LookupActivity;
		if (!arrayList.Contains(lookupActivity.LookupFunction))
		{
			validationErrorCollection.Add(ValidationError.GetNotSetValidationError("LookupFunction"));
		}
		return validationErrorCollection;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WorkflowActions.LookupActivityValidator" /> class.</summary>
	public LookupActivityValidator()
	{
	}
}
