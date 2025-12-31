using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Xml.Linq;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.AppManagement;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.AppModel;

[Guid("E35199BF-3211-4334-A279-A8752D370E55")]
internal sealed class AppPermissionProvider : SPAppPermissionProvider
{
	private class PermissionControl : CompositeControl
	{
		private SPAppPermissionRequestContext permissionRequestContext;

		private Label descriptionLabel;

		public PermissionControl(SPAppPermissionRequestContext permissionRequestContext)
		{
			this.permissionRequestContext = permissionRequestContext;
			this.permissionRequestContext.PermissionGranting += GrantingAccess;
			this.permissionRequestContext.PermissionGrant += GrantAccess;
		}

		protected override void CreateChildControls()
		{
			base.CreateChildControls();
			descriptionLabel = new Label();
			descriptionLabel.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AppModel_QueryAsUserIgnoreAppPrincipalRight_DisplayName));
			Controls.Add(descriptionLabel);
		}

		private void GrantingAccess(object sender, EventArgs args)
		{
			EnsureChildControls();
		}

		private void GrantAccess(object sender, EventArgs args)
		{
			EnsureChildControls();
			Microsoft.Office.Server.Search.AppModel.AppPermission appPermission = Microsoft.Office.Server.Search.AppModel.AppPermission.Create(canQueryAsUserIgnoreAppPrincipal: true);
			permissionRequestContext.SetTenantScopedPermissions(appPermission.Serialize());
		}

		public override void Dispose()
		{
			base.Dispose();
		}
	}

	public const string TypeId = "E35199BF-3211-4334-A279-A8752D370E55";

	private const string ScopeSearchAttributeValue = "http://sharepoint/search";

	private const string NameQueryAsUserAttributeValue = "QueryAsUserIgnoreAppPrincipal";

	private const string ScopeAliasFastSearch = "FastSearch";

	private const string ScopeAliasTenant = "AllSites";

	private readonly IList<string> ScopeFastSearchPerms = new List<string> { "QuerySP", "QueryEX" };

	private readonly IList<string> ScopeTenantsPerms = new List<string> { "Read", "Write", "Manage", "FullControl" };

	private static IDictionary<string, string> permissionMap;

	public override string DisplayName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AppModel_SearchAppPermissionProvider_DisplayName);

	private static IDictionary<string, string> PermissionAliasMap
	{
		get
		{
			if (permissionMap == null)
			{
				IDictionary<string, string> dictionary = new Dictionary<string, string>();
				dictionary.Add("sites.search.all", "fastSearch.querysp");
				permissionMap = dictionary;
			}
			return permissionMap;
		}
	}

	public override bool CanHandle(Uri permissionRequestScope)
	{
		if (permissionRequestScope != null)
		{
			return string.Equals(permissionRequestScope.ToString(), "http://sharepoint/search", StringComparison.OrdinalIgnoreCase);
		}
		return false;
	}

	public override Control CreateControl(SPAppPermissionRequestContext permissionRequestContext)
	{
		if (permissionRequestContext == null)
		{
			throw new ArgumentNullException("permissionRequestContext");
		}
		Control result = null;
		if (RequestingQueryAsUser(permissionRequestContext.PermissionRequestXml))
		{
			result = new PermissionControl(permissionRequestContext);
		}
		return result;
	}

	public override void GeneratePermissionDescriptionHtml(XElement permissionRequestXml, HtmlTextWriter writer)
	{
		if (permissionRequestXml == null)
		{
			throw new ArgumentNullException("permissionRequestXml");
		}
		if (writer == null)
		{
			throw new ArgumentNullException("writer");
		}
		if (RequestingQueryAsUser(permissionRequestXml))
		{
			writer.RenderBeginTag(HtmlTextWriterTag.Div);
			writer.RenderBeginTag(HtmlTextWriterTag.Div);
			writer.WriteEncodedText(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AppModel_QueryAsUserIgnoreAppPrincipalRight_DisplayName));
			writer.RenderEndTag();
			writer.RenderEndTag();
		}
	}

	public override void GrantPermissionsWithoutConsent(SPAppPermissionRequestContext permRequestContext)
	{
		if (permRequestContext != null && VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SearchAppPermissionScopes) && SPAppPermissionProvider.DoesAppContainPermissionRequestForScope(permRequestContext.PermissionRequestXml, new Uri("http://sharepoint/search")))
		{
			permRequestContext.SetTenantScopedPermissions(Microsoft.Office.Server.Search.AppModel.AppPermission.Create(canQueryAsUserIgnoreAppPrincipal: true).Serialize());
			ULS.SendTraceTag(6853588u, ULSCat.msoulscat_SEARCH_AppModel, ULSTraceLevel.Medium, "Granting Search permissions for well-known app principals [ProviderName = {0}]", DisplayName);
		}
	}

	public override void GrantPermissionsWithoutConsentFromToken(SPAppPermissionRequestContext permRequestContext)
	{
		bool flag = VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SearchAppPermissionScopes);
		if (permRequestContext == null || string.IsNullOrWhiteSpace(permRequestContext.PermissionScopeString) || !flag)
		{
			ULS.SendTraceTag(6853589u, ULSCat.msoulscat_SEARCH_AppModel, ULSTraceLevel.Medium, "Not granting search permissions from token, flighted={1} [ProviderName = {0}]", DisplayName, flag);
			return;
		}
		string permissionScopeString = permRequestContext.PermissionScopeString;
		if (CheckScopeAndPermission("FastSearch", ScopeFastSearchPerms, permissionScopeString))
		{
			permRequestContext.SetTenantScopedPermissions(Microsoft.Office.Server.Search.AppModel.AppPermission.Create(canQueryAsUserIgnoreAppPrincipal: true).Serialize());
			ULS.SendTraceTag(6853590u, ULSCat.msoulscat_SEARCH_AppModel, ULSTraceLevel.Medium, "Granting Search permissions from token using scope '{1}' [ProviderName = {0}]", DisplayName, "FastSearch");
		}
		else if (CheckScopeAndPermission("AllSites", ScopeTenantsPerms, permissionScopeString))
		{
			permRequestContext.SetTenantScopedPermissions(Microsoft.Office.Server.Search.AppModel.AppPermission.Create(canQueryAsUserIgnoreAppPrincipal: true).Serialize());
			ULS.SendTraceTag(6853591u, ULSCat.msoulscat_SEARCH_AppModel, ULSTraceLevel.Medium, "Granting Search permissions from token using scope '{1}' [ProviderName = {0}]", DisplayName, "AllSites");
		}
		else
		{
			ULS.SendTraceTag(6853592u, ULSCat.msoulscat_SEARCH_AppModel, ULSTraceLevel.Medium, "Not granting Search permissions from token since permission is {1} - [ProviderName = {0}]", DisplayName, permissionScopeString);
		}
	}

	public override string[] GeneratePermissionDescriptionStrings(XElement permissionRequestXml)
	{
		if (permissionRequestXml == null)
		{
			throw new ArgumentNullException("permissionRequestXml");
		}
		List<string> list = new List<string>();
		if (RequestingQueryAsUser(permissionRequestXml))
		{
			list.Add(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AppModel_QueryAsUserIgnoreAppPrincipalRight_DisplayName));
		}
		return list.ToArray();
	}

	protected override IEnumerable<string> GetMissingServiceDependencyNames(Uri permissionRequestScope, SPWeb hostWeb)
	{
		if (!CanHandle(permissionRequestScope))
		{
			throw new InvalidOperationException();
		}
		List<string> list = new List<string>();
		SPServiceContext context = SPServiceContext.GetContext(hostWeb.Site);
		if (context == null || context.GetDefaultProxy(typeof(SearchServiceApplicationProxy)) == null)
		{
			list.Add(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AppModel_SearchServiceDisplayName));
		}
		return list;
	}

	private bool CheckScopeAndPermission(string scopeAlias, IEnumerable<string> permissions, string permissionScopeString)
	{
		IList<string> permissionsFound = null;
		if (SPAppPermissionProvider.DoesAppContainPermissionRequestForScope(permissionScopeString, scopeAlias, out permissionsFound) && permissionsFound.Any((string right) => permissions.Any((string rightFound) => right.ToUpperInvariant().Contains(rightFound.ToUpperInvariant()))))
		{
			return true;
		}
		return false;
	}

	private static XElement GetRight(XElement permissionRequestXml, string scope, out string right)
	{
		right = null;
		IEnumerable<XElement> source = from elem in permissionRequestXml.Elements(SPAppPermissionProvider.AppPermissionRequestElement)
			where elem.Attribute(SPAppPermissionProvider.AppPermissionRequestScopeAttribute) != null && elem.Attribute(SPAppPermissionProvider.AppPermissionRequestScopeAttribute).Value == scope
			select elem;
		XElement xElement = source.FirstOrDefault();
		if (xElement != null && xElement.Attribute(SPAppPermissionProvider.AppPermissionRequestRightAttribute) != null)
		{
			right = xElement.Attribute(SPAppPermissionProvider.AppPermissionRequestRightAttribute).Value;
		}
		return xElement;
	}

	private static bool RequestingQueryAsUser(XElement permissionRequestXml)
	{
		if (GetRight(permissionRequestXml, "http://sharepoint/search", out var right) != null)
		{
			return string.CompareOrdinal(right, "QueryAsUserIgnoreAppPrincipal") == 0;
		}
		return false;
	}

	public static void CheckQueryAsUserIgnoreAppPrincipal(Microsoft.Office.Server.Search.Query.Query query)
	{
		SPAppRequestContext current = SPAppRequestContext.Current;
		if (current == null)
		{
			return;
		}
		bool flag = false;
		SPServiceContext current2 = SPServiceContext.Current;
		if (current2 != null)
		{
			flag = current.HasFullControl(current2);
		}
		if (flag)
		{
			return;
		}
		ULS.SendTraceTag(1713809u, ULSCat.msoulscat_SEARCH_AppModel, ULSTraceLevel.Monitorable, "Validating app permissions during query execution for appid {0}", current.AppIdentifier);
		SPAppPrincipalTenantPermissionInfo tenantPermissionInfo = current.GetTenantPermissionInfo(SPServiceContext.Current, new Guid("E35199BF-3211-4334-A279-A8752D370E55"));
		bool flag2 = false;
		if (tenantPermissionInfo != null)
		{
			byte[] permBinary = tenantPermissionInfo.GetPermBinary();
			if (Microsoft.Office.Server.Search.AppModel.AppPermission.TryDeserialize(permBinary, out var perm) && perm.CanQueryAsUserIgnoreAppPrincipal)
			{
				flag2 = true;
			}
		}
		if (!flag2)
		{
			SPAppPrincipalPermissionsManager sPAppPrincipalPermissionsManager = new SPAppPrincipalPermissionsManager(SPContext.Current.Web);
			SPAppPrincipal appPrincipal = current.GetAppPrincipal(SPServiceContext.Current);
			SPAppPrincipalPermissionKind appPrincipalSiteSubscriptionContentPermission = sPAppPrincipalPermissionsManager.GetAppPrincipalSiteSubscriptionContentPermission(appPrincipal);
			flag2 = appPrincipalSiteSubscriptionContentPermission == SPAppPrincipalPermissionKind.Read || appPrincipalSiteSubscriptionContentPermission == SPAppPrincipalPermissionKind.Write || appPrincipalSiteSubscriptionContentPermission == SPAppPrincipalPermissionKind.Manage || appPrincipalSiteSubscriptionContentPermission == SPAppPrincipalPermissionKind.FullControl;
		}
		if (!flag2)
		{
			KeywordQueryProperties keywordQueryProperties = query.QueryProperties as KeywordQueryProperties;
			SPWeb web = SPContext.Current.Web;
			if (keywordQueryProperties == null)
			{
				string message = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AppModel_QueryAsUserIgnoreAppPrincipalRight_DeniedException);
				throw new UnauthorizedAccessException(message);
			}
			ULS.SendTraceTag(2430473u, ULSCat.msoulscat_SEARCH_AppModel, ULSTraceLevel.Medium, "AppPrincipal: {0} does not have query permissions. Setting query scope to {1}.", current.AppIdentifier, web.NonHostHeaderUrl);
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append(keywordQueryProperties.HiddenConstraints);
			stringBuilder.Append(" site:\"" + web.NonHostHeaderUrl + "\" ");
			keywordQueryProperties.HiddenConstraints = stringBuilder.ToString();
		}
	}

	public override IEnumerable<string> GetSupportedAppPermissionsFromToken(IEnumerable<string> appPermissions)
	{
		if (appPermissions == null)
		{
			return null;
		}
		IList<string> permissionsFound = null;
		IList<string> list = new List<string>();
		foreach (string appPermission in appPermissions)
		{
			string value = null;
			if (PermissionAliasMap.TryGetValue(appPermission, out value))
			{
				list.Add(value);
			}
			else if (SPAppPermissionProvider.DoesAppContainPermissionRequestForScope(appPermission, "FastSearch", out permissionsFound))
			{
				list.Add(appPermission);
			}
		}
		return list;
	}
}
