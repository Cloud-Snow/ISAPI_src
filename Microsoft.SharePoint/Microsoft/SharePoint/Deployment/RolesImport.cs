using System;
using System.Data.SqlClient;
using System.Xml;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Deployment;

internal class RolesImport : SqlBatchImport
{
	private bool m_bImportRole;

	public RolesImport(ImportStreamingContext context, SPSite site, SPWeb web, XmlReader xr, int iBatchSize)
		: base(context, site, web, xr, bComplexElement: false, iBatchSize, "Roles", "Role")
	{
		m_bImportRole = web.HasUniqueRoleDefinitions;
	}

	public override bool ShouldRun(SPDeploymentSettings settings, DeploymentStreamingContext context)
	{
		if (base.ShouldRun(settings, context))
		{
			return SecurityCheck.OnRoleImport(context, base.Web);
		}
		return false;
	}

	public override void ProcessSimpleElement(ImportStreamingContext context, XmlReader xr, SqlSession session, SqlCommand comm, int iRow)
	{
		ReadAttribute.String(xr, "Title", out var str, bRequired: true, null, "ImportRolesError");
		ReadAttribute.String(xr, "Description", out var str2, bRequired: true, null, "ImportRolesError");
		ReadAttribute.Boolean(xr, "Hidden", out var b, bRequired: true, bDefault: false, "ImportRolesError");
		ReadAttribute.Int32(xr, "RoleOrder", out var i, bRequired: false, 0, "ImportRolesError");
		ReadAttribute.Int32(xr, "Type", out var i2, bRequired: false, 0, "ImportRolesError");
		ReadAttribute.Ulong(xr, "PermMask", out var ul, bRequired: true, 0uL, "ImportRolesError");
		ReadAttribute.Int32(xr, "RoleId", out var i3, bRequired: true, 0, "ImportRolesError");
		context.Settings.Logger.Log(DeploymentLogSeverity.Progress, SPResource.GetString("RoleImportExport", SPResource.GetString("Importing"), str));
		SPRoleDefinition sPRoleDefinition = null;
		SPRoleDefinition sPRoleDefinition2 = null;
		try
		{
			string localizedString = SPUtility.GetLocalizedString(str, null, base.Web.Language);
			using (new ThreadCultureScope(base.Web))
			{
				sPRoleDefinition = base.Web.RoleDefinitions[localizedString];
			}
		}
		catch (SPException)
		{
			sPRoleDefinition = null;
		}
		try
		{
			sPRoleDefinition2 = base.Web.RoleDefinitions.GetById(i3);
		}
		catch (ArgumentException)
		{
			sPRoleDefinition2 = null;
		}
		catch (SPException)
		{
			sPRoleDefinition2 = null;
		}
		if (m_bImportRole)
		{
			int rid;
			if (sPRoleDefinition == null)
			{
				rid = base.Web.Request.AddRoleDef(base.Web.Url, str, str2, b, i, ul, (byte)i2, (sPRoleDefinition2 == null) ? i3 : 0);
			}
			else
			{
				rid = sPRoleDefinition.Id;
				base.Web.Request.UpdateRoleDef(base.Web.Url, sPRoleDefinition.Id, str, str2, i, (byte)i2, ul, ul != (ulong)sPRoleDefinition.BasePermissions);
			}
			base.Web.RoleDefinitions.ClearAllVars();
			context.ObjectManager.AddRoleMap(base.Web, i3, rid);
		}
		else if (sPRoleDefinition != null)
		{
			context.ObjectManager.AddRoleMap(base.Web, i3, sPRoleDefinition.Id);
		}
	}
}
