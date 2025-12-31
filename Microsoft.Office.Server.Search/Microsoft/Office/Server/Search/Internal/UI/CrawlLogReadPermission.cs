using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

public class CrawlLogReadPermission : SearchAdminPageBase
{
	private const string tenantAdminPage = "TA_searchadministration.aspx";

	protected PeopleEditor PeopleEditorAdmins;

	protected ClientPeoplePicker PeopleEditorAdminsClientPicker;

	protected Button BtnSubmit;

	private SearchServiceApplicationProxy proxy;

	private Guid tenantId;

	public override string PageToRedirectOnCancel => "TA_searchadministration.aspx";

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreInit(EventArgs e)
	{
		base.RequiresHighReliability = true;
		base.OnPreInit(e);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (!SPUtility.IsCompatibilityLevel15Up)
		{
			PeopleEditorAdmins.ValidateResolvedEntity = false;
		}
		if (base.IsPostBack)
		{
			return;
		}
		EnsureSSAProxy();
		List<string> crawlLogPrincipal = proxy.GetCrawlLogPrincipal(tenantId);
		ArrayList arrayList = new ArrayList();
		foreach (string item2 in crawlLogPrincipal)
		{
			PickerEntity pickerEntity = new PickerEntity();
			pickerEntity.Key = item2;
			pickerEntity.IsResolved = false;
			arrayList.Add(pickerEntity);
		}
		if (SPUtility.IsCompatibilityLevel15Up)
		{
			List<PickerEntity> list = new List<PickerEntity>();
			foreach (PickerEntity item3 in arrayList)
			{
				list.Add(item3);
			}
			PeopleEditorAdminsClientPicker.AddEntities(list);
		}
		else
		{
			PeopleEditorAdmins.UpdateEntities(arrayList);
		}
	}

	protected void BtnSubmit_Click(object sender, EventArgs e)
	{
		EnsureSSAProxy();
		List<string> list = new List<string>();
		ArrayList arrayList = new ArrayList();
		if (SPUtility.IsCompatibilityLevel15Up)
		{
			foreach (PickerEntity allEntity in PeopleEditorAdminsClientPicker.AllEntities)
			{
				arrayList.Add(allEntity);
			}
		}
		else
		{
			arrayList = PeopleEditorAdmins.Entities;
		}
		List<string> crawlLogPrincipal = proxy.GetCrawlLogPrincipal(tenantId);
		List<string> list2 = crawlLogPrincipal;
		foreach (PickerEntity item in arrayList)
		{
			string key = item.Key;
			if (!crawlLogPrincipal.Contains(key.ToLowerInvariant()))
			{
				list.Add(key.ToLowerInvariant());
			}
			else
			{
				list2.Remove(key.ToLowerInvariant());
			}
		}
		proxy.UpdateCrawlLogPrincipal(tenantId, list, list2);
		SPUtility.Redirect("searchadmin/TA_searchadministration.aspx", SPRedirectFlags.RelativeToLayoutsPage, Context);
	}

	private void EnsureSSAProxy()
	{
		SPContext current = SPContext.Current;
		if (current == null)
		{
			throw new InvalidOperationException();
		}
		if (current.Site == null)
		{
			ULS.SendTraceTag(2148060u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CrawlLogReadPermission: SPContext.Current.Site is null");
			throw new SPException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SPContextCurrentSiteNull));
		}
		if (current.Site.SiteSubscription == null || null == current.Site.SiteSubscription.Id)
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "TenantAdminNoSiteSubscription"));
		}
		SPSite site = current.Site;
		tenantId = current.Site.SiteSubscription.Id.Id;
		SPServiceContext context = SPServiceContext.GetContext(site);
		proxy = context.GetDefaultProxy(typeof(SearchServiceApplicationProxy)) as SearchServiceApplicationProxy;
		if (proxy == null)
		{
			ULS.SendTraceTag(2148061u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CrawlLogReadPermission: SearchServiceApplicationProxy is null.");
			throw new SPException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchServiceProxy));
		}
	}
}
