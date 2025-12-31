using System.Workflow.ComponentModel.Compiler;

namespace Microsoft.Office.Workflow.Actions;

public sealed class BuildAssignmentsXmlActivityValidator : ActivityValidator
{
	public override ValidationErrorCollection Validate(ValidationManager manager, object obj)
	{
		return base.Validate(manager, obj);
	}
}
