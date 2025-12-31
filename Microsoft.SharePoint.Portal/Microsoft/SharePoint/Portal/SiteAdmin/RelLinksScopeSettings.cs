using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.SiteAdmin;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class RelLinksScopeSettings : SiteAdminPage
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected RemoteScopes ScopesObject;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Scope RelatedLinksScope;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected LinkPicker LinkPickerInstance;

	protected Microsoft.SharePoint.WebControls.InputFormSection LinkPickerSection;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Button BtnOk;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Button BtnCancel;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageLevelError PageLevelError;

	private bool DoesRelatedLinksScopeExist => CurrentScope != null;

	private Scope CurrentScope
	{
		get
		{
			EnsureRelatedLinksScope();
			return RelatedLinksScope;
		}
	}

	private RemoteScopes Scopes
	{
		get
		{
			EnsureScopes();
			return ScopesObject;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public RelLinksScopeSettings()
	{
	}

	private void Page_Load(object sender, EventArgs e)
	{
		SPSite contextSite = SPControl.GetContextSite(Context);
		if (!contextSite.RootWeb.CurrentUser.IsSiteAdmin)
		{
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
		SPServiceContext current = SPServiceContext.Current;
		SearchServiceApplicationProxy searchServiceApplicationProxy = current.GetDefaultProxy(typeof(SearchServiceApplicationProxy)) as SearchServiceApplicationProxy;
		if (searchServiceApplicationProxy == null)
		{
			SetPageLevelError(StringResourceManager.GetString(LocStringId.RelLinksScopeSettings_SearchAppError_Text));
			LinkPickerSection.Visible = false;
			BtnOk.Visible = false;
			BtnCancel.Visible = false;
		}
		else
		{
			InitializeControls();
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		InitializeComponent();
		base.OnInit(e);
	}

	private void InitializeComponent()
	{
		BtnOk.Click += BtnOk_Click;
		BtnCancel.Click += BtnCancel_Click;
	}

	private void InitializeControls()
	{
		LinkPickerInstance.Enabled = true;
		LinkPickerInstance.Visible = true;
		if (DoesRelatedLinksScopeExist)
		{
			LinkPickerInstance.Initialize(CurrentScope);
		}
	}

	private Scope EnsureRelatedLinksScope()
	{
		if (RelatedLinksScope == null)
		{
			SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
			string name = contextWeb.ID.ToString("D", CultureInfo.InvariantCulture);
			try
			{
				RelatedLinksScope = Scopes.GetScope(null, name);
				return RelatedLinksScope;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(930115176u, ULSCat.msoulscat_SPS_Administration, ULSTraceLevel.High, "EnsureRelatedLinksScope: {0}", ex);
				RelatedLinksScope = null;
			}
		}
		return RelatedLinksScope;
	}

	private void SetPageLevelError(LocStringId errorLocId)
	{
		PageLevelError.ErrorTextLocId = errorLocId;
	}

	private void SetPageLevelError(string strError)
	{
		PageLevelError.ErrorText = strError;
	}

	private bool CreateSearchScope()
	{
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		string text = contextWeb.ID.ToString("D", CultureInfo.InvariantCulture);
		try
		{
			Scopes.AllScopes.Create(text, text, null, displayInAdminUI: false, null, ScopeCompilationType.ConditionalCompile);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(930115177u, ULSCat.msoulscat_SPS_Administration, ULSTraceLevel.High, "EnsureRelatedLinksScope: {0}", ex);
			SetPageLevelError(ex.ToString());
			return false;
		}
		return true;
	}

	private void EnsureScopes()
	{
		if (ScopesObject == null)
		{
			try
			{
				ScopesObject = new RemoteScopes(SPServiceContext.Current);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(930115178u, ULSCat.msoulscat_SPS_Administration, ULSTraceLevel.High, "EnsureScopes: Error getting search application. {0}", ex);
			}
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="sender"></param>
	/// <param name="e"></param>
	protected void BtnOk_Click(object sender, EventArgs e)
	{
		if (SPUtility.ValidateFormDigest() && Page.IsValid)
		{
			if (DoesRelatedLinksScopeExist)
			{
				LinkPickerInstance.Initialize(CurrentScope);
				LinkPickerInstance.Save();
				SPUtility.Redirect("settings.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current);
			}
			else if (!CreateSearchScope())
			{
				SetPageLevelError(LocStringId.RelLinksScopeSettings_CreateScope_Error_Text);
			}
			else
			{
				LinkPickerInstance.Initialize(CurrentScope);
				LinkPickerInstance.Save();
				SPUtility.Redirect("settings.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current);
			}
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="sender"></param>
	/// <param name="e"></param>
	protected void BtnCancel_Click(object sender, EventArgs e)
	{
		SPUtility.Redirect("settings.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current);
	}
}
