using System;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.WebControls;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class ManageItemSchedulingPage : BasePublishingPage
{
	private const string ListQueryStringParam = "List";

	protected AssetUrlSelector areaWelcomePageSelector;

	protected CheckBox enableSchedulingCheckbox;

	protected DelegateValidationControl enableSchedulingValidation;

	public static readonly SPBasePermissions RequiredRightsMask = SPBasePermissions.ManageLists;

	private SPList currentList;

	protected override SPBasePermissions RightsRequired => RequiredRightsMask;

	protected SPList CurrentList
	{
		get
		{
			if (currentList == null)
			{
				string text = SPHttpUtility.UrlKeyValueDecode(base.Request.QueryString["List"]);
				if (!string.IsNullOrEmpty(text))
				{
					Guid uniqueID = new Guid(text);
					currentList = base.CurrentPublishingWeb.Web.Lists[uniqueID];
				}
			}
			return currentList;
		}
	}

	protected void ButtonOkUpdatePageClick(object sender, EventArgs e)
	{
		if (enableSchedulingCheckbox.Checked)
		{
			ScheduledItem.RegisterSchedulingEventOnList(CurrentList);
		}
		else if (!enableSchedulingCheckbox.Checked)
		{
			ScheduledItem.DisableSchedulingOnList(CurrentList);
		}
		RedirectToFinishUrl();
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (!Page.IsPostBack)
		{
			enableSchedulingCheckbox.Enabled = ScheduledItem.GetCanListPropertiesSupportScheduling(CurrentList);
			enableSchedulingCheckbox.Checked = ScheduledItem.GetIsSchedulingEventRegisteredOnList(CurrentList);
			enableSchedulingValidation.ValidationCallback = EnableSchedulingValidationCallback;
			enableSchedulingValidation.Validate();
		}
	}

	private void EnableSchedulingValidationCallback(DelegateValidationControl validationControl)
	{
		if (!(validationControl.IsValid = ScheduledItem.GetCanListPropertiesSupportScheduling(CurrentList)))
		{
			validationControl.ErrorMessage = Resources.GetString("ErrorListDoesNotSupportScheduling");
		}
	}
}
