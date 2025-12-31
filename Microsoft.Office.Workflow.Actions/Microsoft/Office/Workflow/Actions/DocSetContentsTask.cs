using System;
using System.ComponentModel;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using Microsoft.Office.DocumentManagement.DocumentSets;
using Microsoft.Office.Workflow.Utility;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.Office.Workflow.Actions;

[ActivityValidator(typeof(OfficeTaskValidator))]
[Designer(typeof(OfficeTaskDesigner))]
[SRDescription(SR.Ids.OfficeTaskDescription)]
public class DocSetContentsTask : OfficeTask
{
	private int m_iStage;

	public static DependencyProperty AssigneesColumnProperty = DependencyProperty.Register("AssigneesColumn", typeof(string), typeof(DocSetContentsTask));

	[ValidationOption(ValidationOption.Optional)]
	public string AssigneesColumn
	{
		get
		{
			return (string)GetValue(AssigneesColumnProperty);
		}
		set
		{
			SetValue(AssigneesColumnProperty, value);
		}
	}

	protected internal override void CreateTaskAssignments()
	{
		SPFieldCollection fields = base.List.Fields;
		SPField sPField = null;
		try
		{
			sPField = fields[AssigneesColumn];
		}
		catch
		{
			throw new ArgumentException(SR.GetString(SR.Ids.NoSuchColumnError, base.CurrentUICulture));
		}
		if (sPField.Type != SPFieldType.User)
		{
			throw new ArgumentException(SR.GetString(SR.Ids.ColumnWrongTypeError, base.CurrentUICulture));
		}
		base.Assignments = StageContainer.CreateSimple();
		SPFolder folder = base.CurrentWeb.GetFolder(base.Item.Url);
		SPQuery sPQuery = new SPQuery();
		sPQuery.Folder = folder;
		sPQuery.ListItemCollectionPosition = null;
		sPQuery.ViewAttributes = "Scope=\"Recursive\"";
		sPQuery.RowLimit = 200u;
		sPQuery.ViewFields = "<FieldRef Name=\"" + sPField.InternalName + "\"/>";
		do
		{
			SPListItemCollection items = base.List.GetItems(sPQuery);
			if (items.Count == 0)
			{
				break;
			}
			AddStagesForItems(items, sPField);
			sPQuery.ListItemCollectionPosition = items.ListItemCollectionPosition;
		}
		while (sPQuery.ListItemCollectionPosition != null);
		DoGroupExpansionPreCheck(new Contact[0]);
	}

	private void AddStagesForItems(SPListItemCollection items, SPField field)
	{
		bool allowMultipleValues = (field as SPFieldLookup).AllowMultipleValues;
		foreach (SPListItem item in items)
		{
			if (!DocumentSet.ShouldSkipItem(item))
			{
				object obj = item[field.InternalName];
				Stage stage = ((!allowMultipleValues) ? Stage.StageFromStrUser((string)obj, item.ID, base.SuperWeb) : Stage.StageFromSPFieldUserValueCollection((SPFieldUserValueCollection)obj, item.ID, base.SuperWeb));
				stage.StageNumber = m_iStage++;
				base.Assignments.AddStage(stage);
			}
		}
	}

	protected override void AssignNextSetOfTasks(ActivityExecutionContext context, ITaskService taskInterface)
	{
		do
		{
			AssignNextSetOfTasksForCurrentStage(context, taskInterface);
		}
		while (MoveToNextStage());
		EnableModificationUpdateReviewers(context);
	}
}
