using System.Workflow.Activities;
using System.Workflow.ComponentModel.Compiler;

namespace Microsoft.Office.Workflow.Actions;

[ActivityValidator(typeof(OfficeTaskChildValidator))]
[SRDescription(SR.Ids.OnTaskProcessStartedDescription)]
public class OnTaskProcessStarted : SequenceActivity
{
}
