using System;
using System.ComponentModel;
using System.Workflow.ComponentModel.Compiler;

namespace Microsoft.Office.Workflow.Actions;

[ActivityValidator(typeof(OfficeTaskValidator))]
[Designer(typeof(OfficeTaskDesigner))]
[SRDescription(SR.Ids.OfficeTaskDescription)]
[Serializable]
public class CollectFeedbackTaskProcess : OfficeTask
{
}
