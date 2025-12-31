using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

internal class PermissionsHelper
{
	private WorkflowContext m_context = null;

	private SPRoleDefinition m_limitedAccess = null;

	private Dictionary<int, SPRoleDefinition> m_rolesById = null;

	private Dictionary<string, SPRoleDefinition> m_rolesByValue = null;

	private SPWeb Web => m_context.Web;

	private int LimitedAccessRoleId
	{
		get
		{
			if (m_limitedAccess == null)
			{
				m_limitedAccess = Web.RoleDefinitions.GetByType(SPRoleType.Guest);
			}
			if (m_limitedAccess == null)
			{
				throw new InvalidOperationException();
			}
			return m_limitedAccess.Id;
		}
	}

	private PermissionsHelper()
	{
	}

	internal PermissionsHelper(WorkflowContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException();
		}
		m_context = context;
	}

	private SPRoleDefinition GetRoleById(int roleId)
	{
		if (m_rolesById == null)
		{
			m_rolesById = new Dictionary<int, SPRoleDefinition>();
		}
		if (m_rolesById.ContainsKey(roleId))
		{
			return m_rolesById[roleId];
		}
		try
		{
			m_rolesById[roleId] = Web.RoleDefinitions.GetById(roleId);
		}
		catch (ArgumentException)
		{
			string format = SR.GetString("PermissionsMissingForPermissionsActionCondition");
			ULS.SendTraceTag(946696313u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, string.Format(format, "ID:" + roleId.ToString(CultureInfo.InvariantCulture)));
			throw;
		}
		return m_rolesById[roleId];
	}

	private string GetRoleNameByType(SPRoleType roleType)
	{
		return roleType switch
		{
			SPRoleType.Guest => SPResource.GetString("GuestTitle_V2UPGRADE"), 
			SPRoleType.Reader => SPResource.GetString("ReaderTitle_V2UPGRADE"), 
			SPRoleType.Contributor => SPResource.GetString("ContributorTitle_V2UPGRADE"), 
			SPRoleType.Editor => SPResource.GetString("EditorTitle"), 
			SPRoleType.WebDesigner => SPResource.GetString("DesignerTitle_V2UPGRADE"), 
			SPRoleType.Administrator => SPResource.GetString("AdminTitle_V2UPGRADE"), 
			_ => throw new ArgumentException(), 
		};
	}

	private SPRoleDefinition GetRoleByValue(string role)
	{
		if (string.IsNullOrEmpty(role))
		{
			throw new ArgumentException("Empty role given!");
		}
		if (m_rolesByValue == null)
		{
			m_rolesByValue = new Dictionary<string, SPRoleDefinition>();
		}
		if (m_rolesByValue.ContainsKey(role))
		{
			return m_rolesByValue[role];
		}
		if (role.StartsWith("T;"))
		{
			string s = role.Substring(2);
			SPRoleType sPRoleType;
			try
			{
				sPRoleType = (SPRoleType)int.Parse(s);
			}
			catch (Exception ex)
			{
				if (ex is FormatException || ex is OverflowException)
				{
					throw new ArgumentException("Invalid role type given");
				}
				throw;
			}
			if (sPRoleType < SPRoleType.None || sPRoleType > SPRoleType.Administrator)
			{
				throw new ArgumentException("Invalid role type given");
			}
			try
			{
				m_rolesByValue[role] = Web.RoleDefinitions.GetByType(sPRoleType);
			}
			catch (ArgumentException)
			{
				string format = SR.GetString("PermissionsMissingForPermissionsActionCondition");
				string roleNameByType = GetRoleNameByType(sPRoleType);
				ULS.SendTraceTag(946696314u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, string.Format(format, roleNameByType));
				throw;
			}
		}
		else
		{
			if (!role.StartsWith("N;"))
			{
				throw new ArgumentException("Role should start with T; or N;!");
			}
			string text = role.Substring(2);
			try
			{
				m_rolesByValue[role] = Web.RoleDefinitions[text];
			}
			catch (SPException)
			{
				string format = SR.GetString("PermissionsMissingForPermissionsActionCondition");
				ULS.SendTraceTag(946696496u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, string.Format(format, text));
				throw;
			}
		}
		return m_rolesByValue[role];
	}

	internal ArrayList ConvertUsers(ArrayList users, List<string> userNames, List<int> groupIds)
	{
		if (users == null)
		{
			throw new ArgumentNullException();
		}
		ArrayList arrayList = new ArrayList();
		foreach (string user in users)
		{
			if (string.IsNullOrEmpty(user))
			{
				continue;
			}
			if (user.Contains(";#"))
			{
				string[] array = user.Split(new string[1] { ";#" }, StringSplitOptions.None);
				for (int i = 0; i < array.Length; i += 2)
				{
					if (!int.TryParse(array[i], out var result))
					{
						throw new ArgumentException();
					}
					if (userNames != null && groupIds != null)
					{
						SPPrincipal sPPrincipal = null;
						try
						{
							sPPrincipal = Web.SiteUsers.GetByID(result);
							userNames.Add(sPPrincipal.LoginName);
						}
						catch (SPException)
						{
						}
						if (sPPrincipal == null)
						{
							try
							{
								sPPrincipal = Web.SiteGroups.GetByID(result);
								groupIds.Add(sPPrincipal.ID);
							}
							catch (SPException)
							{
							}
						}
					}
					arrayList.Add(result);
				}
				continue;
			}
			try
			{
				SPGroup sPGroup = Web.SiteGroups[user];
				arrayList.Add(sPGroup.ID);
				groupIds?.Add(sPGroup.ID);
			}
			catch (Exception ex3)
			{
				if (!(ex3 is ArgumentException) && !(ex3 is SPException))
				{
					throw;
				}
				goto IL_01ab;
			}
			continue;
			IL_01ab:
			if (Helper.ResolveToUserNameInternal(m_context, user, out var principal))
			{
				if (principal.PrincipalId == -1)
				{
					SPUser sPUser = m_context.SUWeb.SiteUsers[principal.LoginName];
					arrayList.Add(sPUser.ID);
				}
				else
				{
					arrayList.Add(principal.PrincipalId);
				}
				userNames?.Add(principal.LoginName);
				continue;
			}
			string text2 = SR.GetString("UserOrGroupMissingForPermissionsActionCondition");
			ULS.SendTraceTag(946696499u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, text2);
			throw new ArgumentException(text2);
		}
		return arrayList;
	}

	internal ArrayList ConvertRoles(ArrayList roles)
	{
		SPBasePermissions requestedBasePerms = SPBasePermissions.EmptyMask;
		return ConvertRoles(roles, ref requestedBasePerms);
	}

	internal ArrayList ConvertRoles(ArrayList roles, ref SPBasePermissions requestedBasePerms)
	{
		if (roles == null)
		{
			throw new ArgumentNullException();
		}
		requestedBasePerms = SPBasePermissions.EmptyMask;
		ArrayList arrayList = new ArrayList();
		foreach (string role in roles)
		{
			SPRoleDefinition roleByValue = GetRoleByValue(role);
			arrayList.Add(roleByValue.Id);
			requestedBasePerms |= roleByValue.BasePermissions;
		}
		return arrayList;
	}

	internal HybridDictionary GetPermissionsFromParams(ArrayList users, ArrayList roles)
	{
		if (users == null || roles == null)
		{
			throw new ArgumentNullException();
		}
		if (users.Count != roles.Count)
		{
			throw new ArgumentException();
		}
		ArrayList arrayList = new ArrayList();
		ArrayList arrayList2 = new ArrayList();
		int count = users.Count;
		for (int i = 0; i < count; i++)
		{
			arrayList.Add(ConvertUsers(users[i] as ArrayList, null, null));
			arrayList2.Add(ConvertRoles(roles[i] as ArrayList));
		}
		HybridDictionary hybridDictionary = new HybridDictionary();
		for (int i = 0; i < count; i++)
		{
			if (!(arrayList[i] is ArrayList arrayList3))
			{
				throw new ArgumentException();
			}
			foreach (object item in arrayList3)
			{
				if (hybridDictionary[item] == null)
				{
					hybridDictionary[item] = ((ArrayList)arrayList2[i]).Clone();
				}
				else
				{
					hybridDictionary[item] = AddRoles(hybridDictionary[item] as ArrayList, arrayList2[i] as ArrayList);
				}
			}
		}
		return hybridDictionary;
	}

	private ArrayList AddRoles(ArrayList roles1, ArrayList roles2)
	{
		if (roles1 == null || roles2 == null)
		{
			throw new ArgumentNullException();
		}
		ArrayList arrayList = new ArrayList();
		try
		{
			Dictionary<int, int> dictionary = new Dictionary<int, int>();
			foreach (int item in roles1)
			{
				dictionary[item] = item;
			}
			foreach (int item2 in roles2)
			{
				dictionary[item2] = item2;
			}
			foreach (int key in dictionary.Keys)
			{
				arrayList.Add(key);
			}
		}
		catch (InvalidCastException)
		{
			throw new ArgumentException();
		}
		return arrayList;
	}

	private ArrayList SubtractRoles(ArrayList roles1, ArrayList roles2)
	{
		if (roles1 == null || roles2 == null)
		{
			throw new ArgumentNullException();
		}
		ArrayList arrayList = new ArrayList();
		try
		{
			Dictionary<int, int> dictionary = new Dictionary<int, int>();
			foreach (int item in roles1)
			{
				dictionary[item] = item;
			}
			foreach (int item2 in roles2)
			{
				if (dictionary.ContainsKey(item2))
				{
					dictionary.Remove(item2);
				}
			}
			foreach (int key in dictionary.Keys)
			{
				arrayList.Add(key);
			}
		}
		catch (InvalidCastException)
		{
			throw new ArgumentException();
		}
		return arrayList;
	}

	internal bool Contains(ArrayList roles1, ArrayList roles2, bool usePermissionLevel)
	{
		if (roles1 == null || roles2 == null)
		{
			throw new ArgumentNullException();
		}
		ArrayList arrayList = SubtractRoles(roles2, roles1);
		if (arrayList.Count == 0)
		{
			return true;
		}
		if (usePermissionLevel)
		{
			return false;
		}
		SPBasePermissions sPBasePermissions = GetMaskFromRoles(roles1);
		SPBasePermissions sPBasePermissions2 = GetMaskFromRoles(roles2);
		if (!Web.IsRootWeb)
		{
			sPBasePermissions = (SPBasePermissions)((ulong)sPBasePermissions & 0xFFFFFFFFFFBFFFFFuL);
			sPBasePermissions2 = (SPBasePermissions)((ulong)sPBasePermissions2 & 0xFFFFFFFFFFBFFFFFuL);
		}
		if ((sPBasePermissions | sPBasePermissions2) == sPBasePermissions)
		{
			return true;
		}
		return false;
	}

	private SPBasePermissions GetMaskFromRoles(ArrayList roles)
	{
		SPBasePermissions sPBasePermissions = SPBasePermissions.EmptyMask;
		foreach (int role in roles)
		{
			SPRoleDefinition roleById = GetRoleById(role);
			sPBasePermissions |= roleById.BasePermissions;
		}
		return sPBasePermissions;
	}

	internal HybridDictionary AddPermissions(HybridDictionary perms1, HybridDictionary perms2)
	{
		if (perms1 == null || perms2 == null)
		{
			throw new ArgumentNullException();
		}
		HybridDictionary hybridDictionary = new HybridDictionary();
		foreach (object key in perms1.Keys)
		{
			hybridDictionary[key] = perms1[key];
		}
		foreach (object key2 in perms2.Keys)
		{
			if (hybridDictionary.Contains(key2))
			{
				ArrayList arrayList = perms1[key2] as ArrayList;
				ArrayList arrayList2 = perms2[key2] as ArrayList;
				if (arrayList != null && arrayList2 != null)
				{
					hybridDictionary[key2] = AddRoles(arrayList, arrayList2);
				}
			}
			else
			{
				hybridDictionary[key2] = perms2[key2];
			}
		}
		return hybridDictionary;
	}

	internal HybridDictionary SubtractPermissions(HybridDictionary perms1, HybridDictionary perms2)
	{
		if (perms1 == null || perms2 == null)
		{
			throw new ArgumentNullException();
		}
		HybridDictionary hybridDictionary = new HybridDictionary();
		foreach (object key in perms1.Keys)
		{
			hybridDictionary[key] = perms1[key];
		}
		foreach (int key2 in perms2.Keys)
		{
			if (!hybridDictionary.Contains(key2))
			{
				continue;
			}
			ArrayList arrayList = perms1[key2] as ArrayList;
			ArrayList arrayList2 = perms2[key2] as ArrayList;
			if (arrayList != null && arrayList2 != null)
			{
				ArrayList arrayList3 = SubtractRoles(arrayList, arrayList2);
				if (arrayList3.Count > 0)
				{
					hybridDictionary[key2] = arrayList3;
				}
				else
				{
					hybridDictionary.Remove(key2);
				}
			}
		}
		return hybridDictionary;
	}

	internal HybridDictionary RemoveLimitedAccess(HybridDictionary perms)
	{
		if (perms == null)
		{
			throw new ArgumentNullException();
		}
		int limitedAccessRoleId = LimitedAccessRoleId;
		HybridDictionary hybridDictionary = new HybridDictionary();
		try
		{
			foreach (object key in perms.Keys)
			{
				if (!(perms[key] is ArrayList arrayList))
				{
					continue;
				}
				ArrayList arrayList2 = new ArrayList();
				foreach (int item in arrayList)
				{
					if (item != limitedAccessRoleId)
					{
						arrayList2.Add(item);
					}
				}
				if (arrayList2.Count > 0)
				{
					hybridDictionary[key] = arrayList2;
				}
			}
		}
		catch (InvalidCastException)
		{
			throw new ArgumentException();
		}
		return hybridDictionary;
	}

	internal void UpdateListItemPermissions(SPItemKey itemKey, Guid listId, HybridDictionary addPermissions, HybridDictionary removePermissions, IListItemByKeyService hostInterface)
	{
		if (addPermissions == null || removePermissions == null || hostInterface == null)
		{
			throw new ArgumentNullException();
		}
		SPList sPList = Web.Lists[listId];
		if (sPList == null)
		{
			throw new ArgumentException("listId");
		}
		hostInterface.UpdateListItemPermissions(Guid.Empty, listId, itemKey, addPermissions, removePermissions);
	}

	internal static void UpdateAndCachePermissions(IListItemByKeyService hostInterface, PermissionsHelper permsHelper, WorkflowContext __Context, Guid listId, SPItemKey itemKey, HybridDictionary permsToAdd, HybridDictionary permsToRemove)
	{
		SPList list = __Context.Web.Lists[listId];
		permsHelper.UpdateListItemPermissions(itemKey, listId, permsToAdd, permsToRemove, hostInterface);
		HybridDictionary hybridDictionary = __Context.GetCachedPermissions(list, itemKey);
		bool flag = false;
		if (permsToAdd.Count > 0)
		{
			hybridDictionary = permsHelper.AddPermissions(hybridDictionary, permsToAdd);
			flag = true;
		}
		if (permsToRemove.Count > 0)
		{
			hybridDictionary = permsHelper.SubtractPermissions(hybridDictionary, permsToRemove);
			flag = true;
		}
		if (flag)
		{
			__Context.CachePermissions(list, itemKey, hybridDictionary);
		}
	}

	internal static void LogExternalListPermissionUpdateError(WorkflowContext context)
	{
		if (context != null)
		{
			string outcome = SPResource.GetString(Helper.CurrentUICulture(context), "WorkflowExternalListItemPermissionError");
			string errorString = SPResource.GetString(Helper.CurrentUICulture(context), "WorkflowUpdateListItemSpecialPermissionsError");
			Helper.LogError(context, outcome, errorString);
		}
	}

	internal static void AddPermissions(IListItemByKeyService hostInterface, WorkflowContext __Context, ArrayList Users, ArrayList Roles, string ListId, SPItemKey itemKey)
	{
		Guid listGuid = Helper.GetListGuid(__Context, ListId);
		if (__Context.Web.Lists[listGuid].HasExternalDataSource)
		{
			LogExternalListPermissionUpdateError(__Context);
			throw new NotSupportedException();
		}
		PermissionsHelper permissionsHelper = new PermissionsHelper(__Context);
		HybridDictionary permissionsFromParams = permissionsHelper.GetPermissionsFromParams(Users, Roles);
		HybridDictionary permsToRemove = new HybridDictionary();
		UpdateAndCachePermissions(hostInterface, permissionsHelper, __Context, listGuid, itemKey, permissionsFromParams, permsToRemove);
	}

	internal static void RemovePermissions(IListItemByKeyService hostInterface, WorkflowContext __Context, ArrayList Users, ArrayList Roles, string ListId, SPItemKey itemKey)
	{
		Guid listGuid = Helper.GetListGuid(__Context, ListId);
		if (__Context.Web.Lists[listGuid].HasExternalDataSource)
		{
			LogExternalListPermissionUpdateError(__Context);
			throw new NotSupportedException();
		}
		PermissionsHelper permissionsHelper = new PermissionsHelper(__Context);
		HybridDictionary hybridDictionary = new HybridDictionary();
		HybridDictionary permissionsFromParams = permissionsHelper.GetPermissionsFromParams(Users, Roles);
		permissionsHelper.UpdateListItemPermissions(itemKey, listGuid, hybridDictionary, permissionsFromParams, hostInterface);
		UpdateAndCachePermissions(hostInterface, permissionsHelper, __Context, listGuid, itemKey, hybridDictionary, permissionsFromParams);
	}

	internal static void ReplacePermissions(IListItemByKeyService hostInterface, WorkflowContext __Context, ArrayList Users, ArrayList Roles, string ListId, SPItemKey itemKey)
	{
		Guid listGuid = Helper.GetListGuid(__Context, ListId);
		if (__Context.Web.Lists[listGuid].HasExternalDataSource)
		{
			LogExternalListPermissionUpdateError(__Context);
			throw new NotSupportedException();
		}
		SPList list = __Context.Web.Lists[listGuid];
		PermissionsHelper permissionsHelper = new PermissionsHelper(__Context);
		HybridDictionary cachedPermissions = __Context.GetCachedPermissions(list, itemKey);
		HybridDictionary permissionsFromParams = permissionsHelper.GetPermissionsFromParams(Users, Roles);
		HybridDictionary hybridDictionary = permissionsHelper.SubtractPermissions(permissionsFromParams, cachedPermissions);
		HybridDictionary perms = permissionsHelper.SubtractPermissions(cachedPermissions, permissionsFromParams);
		perms = permissionsHelper.RemoveLimitedAccess(perms);
		permissionsHelper.UpdateListItemPermissions(itemKey, listGuid, hybridDictionary, perms, hostInterface);
		HybridDictionary perms2 = permissionsHelper.AddPermissions(cachedPermissions, hybridDictionary);
		perms2 = permissionsHelper.SubtractPermissions(perms2, perms);
		__Context.CachePermissions(list, itemKey, perms2);
	}

	internal static void InheritListItemParentPermissions(IListItemByKeyService hostInterface, WorkflowContext __Context, string ListId, SPItemKey itemKey)
	{
		Guid listGuid = Helper.GetListGuid(__Context, ListId);
		if (__Context.Web.Lists[listGuid].HasExternalDataSource)
		{
			LogExternalListPermissionUpdateError(__Context);
			throw new NotSupportedException();
		}
		hostInterface.ResetListItemPermissions(Guid.Empty, listGuid, itemKey);
		__Context.CacheResetPermissions(__Context.Web.Lists[listGuid], itemKey);
	}
}
