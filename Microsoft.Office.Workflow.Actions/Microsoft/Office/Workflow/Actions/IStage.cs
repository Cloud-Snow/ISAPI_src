using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.Office.Workflow.Utility;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.Office.Workflow.Actions;

internal interface IStage : ICloneable
{
	SPItemKey ItemId { get; set; }

	List<Contact> Contacts { get; }

	AssignmentOrderType AssignmentType { get; set; }

	int StageNumber { get; set; }

	Hashtable AdditionalProperties { get; set; }

	bool IsStageDone { get; }

	bool ExistMoreTasksToAssign { get; }

	void ActivateStage(bool expandGroups, SPWeb currentWeb, CultureInfo currentUICulture, int curAssignedTaskCount);

	void Update(IStage stage);

	OneTaskProperties GetNextTaskProperties();
}
