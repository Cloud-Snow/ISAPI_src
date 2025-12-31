using System;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Administration;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides methods and properties required by the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.QuickDeployAction" /> console action.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class QuickDeployAction : ConsoleAction
{
	[DataContract]
	internal class JsonQuickDeploy
	{
		[DataMember]
		internal string quickDeployFn;
	}

	private const string QuickDeployPostBackEventArgument = "quickDeploy";

	/// <summary>Gets the SPBasePermissions object required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.AddListItems;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl => "javascript:" + QuickDeployPostBack();

	/// <summary>Initializes this specific console action. </summary>
	public QuickDeployAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("QuickDeployPage"));
	}

	/// <summary>Allows the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.QuickDeployAction" /> object to specify whether it should be enabled or disabled without being restricted to what is defined in the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> enumeration.</summary>
	/// <returns>A Boolean value that represents whether the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.QuickDeployAction" /> object should be enabled.The default return value for this method checks the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.RequiredStates" /> property against the current state of the page.</returns>
	/// <param name="currentState">Bitmask of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> class that represents the current state of the page.</param>
	public override bool IsCurrentlyEnabled(AuthoringStates currentState)
	{
		AuthoringStates currentState2 = ConsoleNode.CurrentState(Page);
		bool flag = false;
		ICacheManager managerForContextSite = CacheManagerFactory.GetManagerForContextSite();
		ICachedArea cachedArea = managerForContextSite.ObjectFactory.CreateObject(PublishingWeb.GetPublishingWeb(SPContext.Current.Web));
		ICachedArea cachedArea2 = cachedArea;
		while (cachedArea2.ParentID != null)
		{
			cachedArea2 = managerForContextSite.ObjectFactory.CreateObjectFromID(cachedArea2.ParentID, NodeTypes.Area, SPContext.Current.Web) as ICachedArea;
		}
		ICachedList childListByUrl = cachedArea2.GetChildListByUrl("Quick Deploy Items");
		if (childListByUrl != null)
		{
			flag = childListByUrl.UserHasRights(SPContext.Current.Web, SPBasePermissions.AddListItems);
		}
		if (flag && (ConsoleNode.IsValidStateForNode(AuthoringStates.IsMajorVersionTrue | AuthoringStates.SaveConflictExistsFalse, currentState2) || ConsoleNode.IsValidStateForNode(AuthoringStates.IsScheduledStatusTrue | AuthoringStates.SaveConflictExistsFalse, currentState2)))
		{
			Collection<Guid> enabledQuickDeployJobsForSite = ContentDeploymentJob.GetEnabledQuickDeployJobsForSite(SPContext.Current.Site);
			if (enabledQuickDeployJobsForSite != null && enabledQuickDeployJobsForSite.Count >= 1)
			{
				return true;
			}
		}
		return false;
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to pass to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "quickDeploy"))
		{
			return;
		}
		try
		{
			if (EnsureItemSavedIfEditMode(forceSave: false))
			{
				PublishingPage publishingPage = PublishingPage.GetPublishingPage(ConsoleUtilities.ContextualListItem);
				publishingPage.QuickDeploy();
				ConsoleUtilities.SetCurrentMessage(new ConsoleMessage(SPHttpUtility.HtmlEncode(Resources.GetFormattedString("MessagePageQuickDeploySuccess"))));
				ULS.SendTraceTag(929459814u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Quick Deployed: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(929459815u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to quick deploy: {0}", ex.Message);
			ConsoleNode consoleNode = new ConsoleNode();
			ConsoleNode consoleNode2 = new ConsoleNode(consoleNode);
			consoleNode2.Action = new ExitWithoutSavingAction();
			consoleNode2.Action.ID = "quickDeployPageErrorActionExitNoSave";
			consoleNode.ChildConsoleNodes.Add(consoleNode2);
			ShowError(ex, new ConsoleError(ex.Message, consoleNode));
		}
		finally
		{
			CachedObjectFactoryUtils.FlushCurrentItemCachedState();
		}
	}

	internal string QuickDeployPostBack()
	{
		return Page.ClientScript.GetPostBackEventReference(this, "quickDeploy");
	}

	public override string[] GetRibbonTabIdsWhereConsoleActionIsShown()
	{
		return new string[1] { "Ribbon.WikiPageTab" };
	}

	public override void RegisterClientData()
	{
		RegisterDefaultScript();
		JsonQuickDeploy jsonQuickDeploy = new JsonQuickDeploy();
		jsonQuickDeploy.quickDeployFn = QuickDeployPostBack();
		jsonQuickDeploy.OutputJson(Page, "quickDeploy");
	}
}
