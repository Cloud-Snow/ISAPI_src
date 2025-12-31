using System;
using System.ComponentModel;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using Microsoft.Office.DocumentManagement.DocumentSets;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Workflow;
using Microsoft.SharePoint.WorkflowActions;

namespace Microsoft.Office.Workflow.Actions;

public class SubmitDocSetActivity : Activity
{
	public static DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(SubmitDocSetActivity));

	public static DependencyProperty ActionProperty = DependencyProperty.Register("Action", typeof(string), typeof(SubmitDocSetActivity));

	public static DependencyProperty DestinationProperty = DependencyProperty.Register("Destination", typeof(string), typeof(SubmitDocSetActivity));

	public static DependencyProperty ExplanationProperty = DependencyProperty.Register("Explanation", typeof(string), typeof(SubmitDocSetActivity));

	public static DependencyProperty ReturnResultProperty = DependencyProperty.Register("ReturnResult", typeof(string), typeof(SubmitDocSetActivity));

	public static DependencyProperty __ListIdProperty = DependencyProperty.Register("__ListId", typeof(string), typeof(SubmitDocSetActivity));

	public static DependencyProperty __ListItemProperty = DependencyProperty.Register("__ListItem", typeof(SPItemKey), typeof(SubmitDocSetActivity));

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[ValidationOption(ValidationOption.Required)]
	public WorkflowContext __Context
	{
		get
		{
			return (WorkflowContext)GetValue(__ContextProperty);
		}
		set
		{
			SetValue(__ContextProperty, value);
		}
	}

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[ValidationOption(ValidationOption.Optional)]
	public string Action
	{
		get
		{
			return (string)GetValue(ActionProperty);
		}
		set
		{
			SetValue(ActionProperty, value);
		}
	}

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[ValidationOption(ValidationOption.Required)]
	public string Destination
	{
		get
		{
			return (string)GetValue(DestinationProperty);
		}
		set
		{
			SetValue(DestinationProperty, value);
		}
	}

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[ValidationOption(ValidationOption.Optional)]
	public string Explanation
	{
		get
		{
			return (string)GetValue(ExplanationProperty);
		}
		set
		{
			SetValue(ExplanationProperty, value);
		}
	}

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[ValidationOption(ValidationOption.Optional)]
	public string ReturnResult
	{
		get
		{
			return (string)GetValue(ReturnResultProperty);
		}
		set
		{
			SetValue(ReturnResultProperty, value);
		}
	}

	[ValidationOption(ValidationOption.Required)]
	public string __ListId
	{
		get
		{
			return (string)GetValue(__ListIdProperty);
		}
		set
		{
			SetValue(__ListIdProperty, value);
		}
	}

	[ValidationOption(ValidationOption.Required)]
	public SPItemKey __ListItem
	{
		get
		{
			return (SPItemKey)GetValue(__ListItemProperty);
		}
		set
		{
			SetValue(__ListItemProperty, value);
		}
	}

	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		ReturnResult = Enum.GetName(typeof(OfficialFileResult), OfficialFileResult.UnknownError);
		if (__Context == null)
		{
			throw new InvalidOperationException();
		}
		SPWeb web = __Context.Web;
		Guid listGuid = Helper.GetListGuid(__Context, __ListId);
		SPList list = web.Lists[listGuid];
		SPListItem listItem = __Context.GetListItem(list, __ListItem);
		int userId = -1;
		TimeSpan ts = TimeSpan.MaxValue;
		try
		{
			userId = __Context.InitiatorUser.ID;
			SPOfficialFileHost sPOfficialFileHost = new SPOfficialFileHost(bCreateUniqueId: false);
			sPOfficialFileHost.OfficialFileUrl = new Uri(Destination);
			try
			{
				sPOfficialFileHost.Action = (SPOfficialFileAction)Enum.Parse(typeof(SPOfficialFileAction), Action);
			}
			catch (ArgumentException)
			{
				throw;
			}
			sPOfficialFileHost.Explanation = Explanation;
			SPFolder folder = web.GetFolder(listItem.Url);
			DocumentSet documentSet = DocumentSet.GetDocumentSet(folder, listItem);
			DateTime utcNow = DateTime.UtcNow;
			OfficialFileResult officialFileResult = OfficialFileResult.Success;
			officialFileResult = documentSet.SendToOfficialFile(string.Empty, out var _, sPOfficialFileHost, __Context.InitiatorUser.LoginName, SPOfficialFileSubmissionMode.Workflow);
			ts = DateTime.UtcNow.Subtract(utcNow);
			ReturnResult = Enum.GetName(typeof(OfficialFileResult), officialFileResult);
		}
		catch (SPException)
		{
		}
		finally
		{
			LogToHistoryList(context, userId, ts);
		}
		return ActivityExecutionStatus.Closed;
	}

	private void LogToHistoryList(ActivityExecutionContext context, int userId, TimeSpan ts)
	{
		ISharePointService service = context.GetService<ISharePointService>();
		if (service == null)
		{
			throw new InvalidOperationException();
		}
		service.LogToHistoryList(base.WorkflowInstanceId, SPWorkflowHistoryEventType.WorkflowComment, userId, ts, ReturnResult, string.Empty, string.Empty);
	}
}
