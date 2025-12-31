using System.Workflow.Activities;
using System.Workflow.ComponentModel.Compiler;

namespace Microsoft.Office.Workflow.Actions;

[ActivityValidator(typeof(OfficeTaskChildValidator))]
[SRDescription(SR.Ids.OnTaskProcessCanceledDescription)]
public class OnTaskProcessCanceled : SequenceActivity
{
}
