using System;
using System.Xml;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Deployment;

internal class RoleXImport : SqlImport
{
	public RoleXImport(ImportStreamingContext context, SPSite site, SPWeb web, XmlReader xr)
		: base(context, site, web, xr, "RoleX")
	{
	}

	public override bool ShouldRun(SPDeploymentSettings settings, DeploymentStreamingContext context)
	{
		if (base.ShouldRun(settings, context))
		{
			return SecurityCheck.OnRoleImport(context, base.Web);
		}
		return false;
	}

	public override void ProcessElement(ImportStreamingContext context, XmlReader xr, SqlSession session)
	{
		string str = null;
		string str2 = null;
		string str3 = null;
		ReadAttribute.String(xr, "Operation", out var str4, bRequired: true, null, "ImportRolesError");
		ReadAttribute.Int32(xr, "OperationCode", out var i, bRequired: true, 0, "ImportRolesError");
		ReadAttribute.String(xr, "Title", out str2, bRequired: false, null, "ImportRolesError");
		ReadAttribute.String(xr, "Description", out str3, bRequired: false, null, "ImportRolesError");
		ReadAttribute.Boolean(xr, "Hidden", out var b, bRequired: false, bDefault: false, "ImportRolesError");
		ReadAttribute.Int32(xr, "RoleOrder", out var i2, bRequired: false, 0, "ImportRolesError");
		ReadAttribute.Int32(xr, "Type", out var i3, bRequired: false, 0, "ImportRolesError");
		ReadAttribute.Ulong(xr, "PermMask", out var ul, bRequired: false, 0uL, "ImportRolesError");
		ReadAttribute.Int32(xr, "RoleId", out var i4, bRequired: false, 0, "ImportRolesError");
		context.Settings.Logger.Log(DeploymentLogSeverity.Progress, SPResource.GetString("RoleImportExport", SPResource.GetString("Importing"), str2));
		ReadAttribute.String(xr, "UserLogin", out str, bRequired: false, null, "ImportRolesError");
		int num = SecurityObjectSerializer.EventTypeCodeFromEventTypeName(str4);
		if ((num & 0x40000) != 0)
		{
			if (i == 0)
			{
				AddOrUpdateRole(base.Web, str2, str3, b, i2, (byte)i3, ul, i4);
			}
			else if ((i & 2) != 0)
			{
				bool copyRoleDefinitions = (i & 8) != 0;
				bool keepRoleAssignments = (i & 0x10) != 0;
				base.Web.BreakRoleDefinitionsInheritance(copyRoleDefinitions, keepRoleAssignments);
			}
			return;
		}
		switch (num)
		{
		case 8388608:
		case 41943040:
			if (i == 0)
			{
				if (str2 == null)
				{
					break;
				}
				try
				{
					string localizedString = SPUtility.GetLocalizedString(str2, null, base.Web.Language);
					using (new ThreadCultureScope(base.Web))
					{
						base.Web.RoleDefinitions.Delete(localizedString);
						break;
					}
				}
				catch (SPException)
				{
					break;
				}
			}
			if (!base.Web.IsRootWeb && (i & 1) != 0)
			{
				base.Web.ResetRoleInheritance();
			}
			break;
		case 16777216:
			AddOrUpdateRole(base.Web, str2, str3, b, i2, (byte)i3, ul, i4);
			break;
		default:
			context.Settings.Logger.Log(DeploymentLogSeverity.Warning, SPResource.GetString("RoleAssignmentFailedImportExport", string.IsNullOrEmpty(str2) ? "N/A" : str2));
			break;
		}
	}

	private void AddOrUpdateRole(SPWeb web, string strTitle, string strDesc, bool bHidden, int roleOrder, byte roleType, ulong ulMask, int roleid)
	{
		if (strTitle == null)
		{
			return;
		}
		SPRoleDefinition sPRoleDefinition;
		try
		{
			string localizedString = SPUtility.GetLocalizedString(strTitle, null, web.Language);
			using (new ThreadCultureScope(web))
			{
				sPRoleDefinition = web.RoleDefinitions[localizedString];
			}
		}
		catch (SPException)
		{
			sPRoleDefinition = null;
		}
		SPRoleDefinition sPRoleDefinition2;
		try
		{
			sPRoleDefinition2 = base.Web.RoleDefinitions.GetById(roleid);
		}
		catch (ArgumentException)
		{
			sPRoleDefinition2 = null;
		}
		catch (SPException)
		{
			sPRoleDefinition2 = null;
		}
		if (sPRoleDefinition == null)
		{
			web.Request.AddRoleDef(web.Url, strTitle, strDesc, bHidden, roleOrder, ulMask, roleType, (sPRoleDefinition2 == null) ? roleid : 0);
		}
		else
		{
			web.Request.UpdateRoleDef(web.Url, sPRoleDefinition.Id, strTitle, strDesc, roleOrder, roleType, ulMask, ulMask != (ulong)sPRoleDefinition.BasePermissions);
		}
		base.Web.RoleDefinitions.ClearAllVars();
	}
}
