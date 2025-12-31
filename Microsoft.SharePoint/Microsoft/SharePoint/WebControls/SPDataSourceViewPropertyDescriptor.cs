using System;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Web.Configuration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

[HostProtection(SecurityAction.LinkDemand, SharedState = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPDataSourceViewPropertyDescriptor : PropertyDescriptor
{
	private Type propertyType;

	private string columnName;

	private string columnNameLower;

	private bool isSystemProperty;

	public override Type ComponentType
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return typeof(SPDataSourceViewResultItem);
		}
	}

	public override Type PropertyType
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return propertyType;
		}
	}

	internal string ColumnName => columnName;

	internal string ColumnNameLower => columnNameLower;

	internal bool IsSystemProperty => isSystemProperty;

	public override AttributeCollection Attributes
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return new AttributeCollection((Attribute[])null);
		}
	}

	public override bool IsReadOnly
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return true;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.SPDataSourceViewPropertyDescriptor" /> class.</summary>
	/// <param name="columnName"></param>
	/// <param name="propertyType"></param>
	public SPDataSourceViewPropertyDescriptor(string columnName, Type propertyType)
		: base(columnName, null)
	{
		this.columnName = columnName;
		columnNameLower = columnName.ToLower(CultureInfo.InvariantCulture);
		this.propertyType = propertyType;
		isSystemProperty = SPDataSource.IsSystemPropertyName(columnName);
	}

	/// <param name="component"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override bool CanResetValue(object component)
	{
		return true;
	}

	/// <param name="component"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override object GetValue(object component)
	{
		if (component is SPDataSourceViewResultItem { ResultItem: not null } sPDataSourceViewResultItem)
		{
			if (sPDataSourceViewResultItem.ResultItem is SPListItem)
			{
				return GetValue(sPDataSourceViewResultItem.ResultItem as SPListItem);
			}
			if (sPDataSourceViewResultItem.ResultItem is SPWeb)
			{
				return GetValue(sPDataSourceViewResultItem.ResultItem as SPWeb);
			}
			if (sPDataSourceViewResultItem.ResultItem is SPList)
			{
				return GetValue(sPDataSourceViewResultItem.ResultItem as SPList);
			}
			throw new InvalidOperationException(SPResource.GetString("ObjectTypeNotCompatibleWithSPDataSourceViewPropertyDescriptor"));
		}
		return null;
	}

	internal object GetValue(SPListItem listItem)
	{
		if (!IsSystemProperty)
		{
			return listItem[ColumnName];
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.Attachments.ColumnNameLower)
		{
			return listItem.Attachments;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.Audit.ColumnNameLower)
		{
			return listItem.Audit;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.CopyDestinations.ColumnNameLower)
		{
			return listItem.CopyDestinations;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.CopyFieldMask.ColumnNameLower)
		{
			return listItem.CopyFieldMask;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.CopySource.ColumnNameLower)
		{
			return listItem.CopySource;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.EffectiveBasePermissions.ColumnNameLower)
		{
			return listItem.EffectiveBasePermissionsForUI;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.Fields.ColumnNameLower)
		{
			return listItem.Fields;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.File.ColumnNameLower)
		{
			return listItem.File;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.FileSystemObjectType.ColumnNameLower)
		{
			return listItem.FileSystemObjectType;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.FirstUniqueAncestor.ColumnNameLower)
		{
			return listItem.FirstUniqueAncestor;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.Folder.ColumnNameLower)
		{
			return listItem.Folder;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.HasUniqueRoleAssignments.ColumnNameLower)
		{
			return listItem.HasUniqueRoleAssignments;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.ID.ColumnNameLower)
		{
			return listItem.ID;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.Index.ColumnNameLower)
		{
			return listItem.Index;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.IsNew.ColumnNameLower)
		{
			return listItem.IsNew;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.ListItems.ColumnNameLower)
		{
			return listItem.ListItems;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.ModerationInformation.ColumnNameLower)
		{
			return listItem.ModerationInformation;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.Name.ColumnNameLower)
		{
			return listItem.Name;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.ParentList.ColumnNameLower)
		{
			return listItem.ParentList;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.Properties.ColumnNameLower)
		{
			return listItem.Properties;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.RecurrenceID.ColumnNameLower)
		{
			return listItem.RecurrenceID;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.ReusableAcl.ColumnNameLower)
		{
			return listItem.ReusableAcl;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.RoleAssignments.ColumnNameLower)
		{
			return listItem.RoleAssignments;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.Title.ColumnNameLower)
		{
			return listItem.Title;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.ToDoTasks.ColumnNameLower)
		{
			return listItem.Tasks;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.UniqueId.ColumnNameLower)
		{
			return listItem.UniqueId;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.Url.ColumnNameLower)
		{
			return listItem.Url;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.Versions.ColumnNameLower)
		{
			return listItem.Versions;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.Web.ColumnNameLower)
		{
			return listItem.Web;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.Workflows.ColumnNameLower)
		{
			return listItem.Workflows;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.Xml.ColumnNameLower)
		{
			return listItem.Xml;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.HasAttachments.ColumnNameLower)
		{
			if (listItem.Attachments.Count > 0)
			{
				return true;
			}
			return false;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListItemSystemProperties.HasFile.ColumnNameLower)
		{
			if (listItem.File != null)
			{
				return true;
			}
			return false;
		}
		throw new InvalidOperationException(SPResource.GetString("TheSpecifiedPropertyNameDoesNotExist", ColumnName));
	}

	internal object GetValue(SPWeb web)
	{
		PropertyDescriptor propertyDescriptor = SPDataSourceViewResultItem.SPWebSystemProperties.DescriptorDictionary[ColumnNameLower];
		if (propertyDescriptor == null)
		{
			throw new InvalidOperationException(SPResource.GetString("TheSpecifiedPropertyNameDoesNotExist", ColumnName));
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.AllowAnonymousAccess.ColumnNameLower)
		{
			return web.AllowAnonymousAccess;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Alerts.ColumnNameLower)
		{
			return web.Alerts;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.AllowAnonymousAccess.ColumnNameLower)
		{
			return web.AllowAnonymousAccess;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.AllowGlobalCatalog.ColumnNameLower)
		{
			return web.AllowGlobalCatalog;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.AllowP2P.ColumnNameLower)
		{
			return web.AllowP2P;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.AllProperties.ColumnNameLower)
		{
			return web.AllProperties;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.AllUsers.ColumnNameLower)
		{
			return web.AllUsers;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.AlternateCssUrl.ColumnNameLower)
		{
			return web.AlternateCssUrl;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.AlternateHeader.ColumnNameLower)
		{
			return web.AlternateHeader;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.AnonymousPermMask64.ColumnNameLower)
		{
			return web.AnonymousPermMask64;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.AnonymousState.ColumnNameLower)
		{
			return web.AnonymousState;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Audit.ColumnNameLower)
		{
			return web.Audit;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.AuthenticationMode.ColumnNameLower)
		{
			return AuthenticationMode.Windows;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Author.ColumnNameLower)
		{
			return web.Author;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.AvailableContentTypes.ColumnNameLower)
		{
			return web.AvailableContentTypes;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.AvailableFields.ColumnNameLower)
		{
			return web.AvailableFields;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Configuration.ColumnNameLower)
		{
			return web.Configuration;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.ContentTypes.ColumnNameLower)
		{
			return web.ContentTypes;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Context.ColumnNameLower)
		{
			return web.Context;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Created.ColumnNameLower)
		{
			return web.Created;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.CurrencyLocaleID.ColumnNameLower)
		{
			return web.CurrencyLocaleID;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.CurrentChangeToken.ColumnNameLower)
		{
			return web.CurrentChangeToken;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.CurrentUser.ColumnNameLower)
		{
			return web.CurrentUser;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.CustomJSUrl.ColumnNameLower)
		{
			return web.CustomJSUrl;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.DataRetrievalServicesSettings.ColumnNameLower)
		{
			return web.DataRetrievalServicesSettings;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.DefaultUrl.ColumnNameLower)
		{
			return web.DefaultUrl;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Description.ColumnNameLower)
		{
			return web.Description;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.DocTemplates.ColumnNameLower)
		{
			return web.DocTemplates;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.EffectiveBasePermissions.ColumnNameLower)
		{
			return web.EffectiveBasePermissions;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.EffectivePresenceEnabled.ColumnNameLower)
		{
			return web.EffectivePresenceEnabled;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.EventHandlersEnabled.ColumnNameLower)
		{
			return web.EventHandlersEnabled;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.EventReceivers.ColumnNameLower)
		{
			return web.EventReceivers;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.ExecuteUrl.ColumnNameLower)
		{
			return web.ExecuteUrl;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Exists.ColumnNameLower)
		{
			return web.Exists;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.ExternalSecurityProviderSetting.ColumnNameLower)
		{
			return web.ExternalSecurityProviderSetting;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Features.ColumnNameLower)
		{
			return web.Features;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Fields.ColumnNameLower)
		{
			return web.Fields;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.FieldTypeDefinitionCollection.ColumnNameLower)
		{
			return web.FieldTypeDefinitionCollection;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Files.ColumnNameLower)
		{
			return web.Files;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.FirstUniqueAncestor.ColumnNameLower)
		{
			return web.FirstUniqueAncestor;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.FirstUniqueAncestorWeb.ColumnNameLower)
		{
			return web.FirstUniqueAncestorWeb;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.FirstUniqueRoleDefinitionWeb.ColumnNameLower)
		{
			return web.FirstUniqueRoleDefinitionWeb;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Folders.ColumnNameLower)
		{
			return web.Folders;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Groups.ColumnNameLower)
		{
			return web.Groups;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.HasExternalSecurityProvider.ColumnNameLower)
		{
			return web.HasExternalSecurityProvider;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.HasUniquePerm.ColumnNameLower)
		{
			return web.HasUniqueRoleAssignments;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.HasUniqueRoleAssignments.ColumnNameLower)
		{
			return web.HasUniqueRoleAssignments;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.HasUniqueRoleDefinitions.ColumnNameLower)
		{
			return web.HasUniqueRoleDefinitions;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.ID.ColumnNameLower)
		{
			return web.ID;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.IgnoreCheckOutLock.ColumnNameLower)
		{
			return web.IgnoreCheckOutLock;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.IncludeSupportingFolders.ColumnNameLower)
		{
			return web.IncludeSupportingFolders;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.IsADAccountCreationMode.ColumnNameLower)
		{
			return web.IsADAccountCreationMode;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.IsADEmailEnabled.ColumnNameLower)
		{
			return web.IsADEmailEnabled;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.IsRootWeb.ColumnNameLower)
		{
			return web.IsRootWeb;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Language.ColumnNameLower)
		{
			return web.Language;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.LastItemModifiedDate.ColumnNameLower)
		{
			return web.LastItemModifiedDate;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Lists.ColumnNameLower)
		{
			return web.Lists;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.ListTemplates.ColumnNameLower)
		{
			return web.ListTemplates;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Locale.ColumnNameLower)
		{
			return web.Locale;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.MasterUrl.ColumnNameLower)
		{
			return web.MasterUrl;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.CustomMasterUrl.ColumnNameLower)
		{
			return web.CustomMasterUrl;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.MeetingCount.ColumnNameLower)
		{
			return web.MeetingCount;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.MeetingInformation.ColumnNameLower)
		{
			return web.MeetingInformation;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Modules.ColumnNameLower)
		{
			return web.Modules;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Name.ColumnNameLower)
		{
			return web.Name;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.ParentWeb.ColumnNameLower)
		{
			return web.ParentWeb;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.ParentWebId.ColumnNameLower)
		{
			return web.ParentWebId;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Permissions.ColumnNameLower)
		{
			return web.Permissions;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.PortalMember.ColumnNameLower)
		{
			return web.PortalMember;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.PortalName.ColumnNameLower)
		{
			return web.PortalName;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.PortalSubscriptionUrl.ColumnNameLower)
		{
			return web.PortalSubscriptionUrl;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.PortalUrl.ColumnNameLower)
		{
			return web.PortalUrl;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.PresenceEnabled.ColumnNameLower)
		{
			return web.PresenceEnabled;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Properties.ColumnNameLower)
		{
			return web.Properties;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.RecycleBin.ColumnNameLower)
		{
			return web.RecycleBin;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.RegionalSettings.ColumnNameLower)
		{
			return web.RegionalSettings;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.ReusableAcl.ColumnNameLower)
		{
			return web.ReusableAcl;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.RoleAssignments.ColumnNameLower)
		{
			return web.RoleAssignments;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.RoleDefinitions.ColumnNameLower)
		{
			return web.RoleDefinitions;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Roles.ColumnNameLower)
		{
			return web.Roles;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.RootFolder.ColumnNameLower)
		{
			return web.RootFolder;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.SafeControls.ColumnNameLower)
		{
			return web.SafeControls;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.ServerNow.ColumnNameLower)
		{
			return web.ServerNow;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.ServerRelativeUrl.ColumnNameLower)
		{
			return web.ServerRelativeUrl;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Site.ColumnNameLower)
		{
			return web.Site;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.SiteGroups.ColumnNameLower)
		{
			return web.SiteGroups;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.SiteUserInfoList.ColumnNameLower)
		{
			return web.SiteUserInfoList;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.SiteUsers.ColumnNameLower)
		{
			return web.SiteUsers;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.SyndicationEnabled.ColumnNameLower)
		{
			return web.SyndicationEnabled;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Theme.ColumnNameLower)
		{
			return null;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.ThemeCssUrl.ColumnNameLower)
		{
			return null;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Title.ColumnNameLower)
		{
			return web.Title;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.TypeCache.ColumnNameLower)
		{
			return web.TypeCache;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Url.ColumnNameLower)
		{
			return web.Url;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.UserInfoListId.ColumnNameLower)
		{
			return web.UserInfoListId;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.UserIsSiteAdmin.ColumnNameLower)
		{
			return web.UserIsSiteAdmin;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.UserIsWebAdmin.ColumnNameLower)
		{
			return web.UserIsWebAdmin;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Users.ColumnNameLower)
		{
			return web.Users;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.ViewStyles.ColumnNameLower)
		{
			return web.ViewStyles;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.Webs.ColumnNameLower)
		{
			return web.Webs;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.WebTemplate.ColumnNameLower)
		{
			return web.WebTemplate;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPWebSystemProperties.WebTemplateId.ColumnNameLower)
		{
			return web.WebTemplateId;
		}
		throw new InvalidOperationException(SPResource.GetString("TheSpecifiedPropertyNameDoesNotExist", ColumnName));
	}

	internal object GetValue(SPList list)
	{
		PropertyDescriptor propertyDescriptor = SPDataSourceViewResultItem.SPListSystemProperties.DescriptorDictionary[ColumnNameLower];
		if (propertyDescriptor == null)
		{
			throw new InvalidOperationException(SPResource.GetString("TheSpecifiedPropertyNameDoesNotExist", ColumnName));
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.AlertTemplate.ColumnNameLower)
		{
			return list.AlertTemplate;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.AllowContentTypes.ColumnNameLower)
		{
			return list.AllowContentTypes;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.AllowDeletion.ColumnNameLower)
		{
			return list.AllowDeletion;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.AllowMultiResponses.ColumnNameLower)
		{
			return list.AllowMultiResponses;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.AnonymousPermMask.ColumnNameLower)
		{
			return list.AnonymousPermMask;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.AnonymousPermMask64.ColumnNameLower)
		{
			return list.AnonymousPermMask64;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.Audit.ColumnNameLower)
		{
			return list.Audit;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.Author.ColumnNameLower)
		{
			return list.Author;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.BaseTemplate.ColumnNameLower)
		{
			return list.BaseTemplate;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.BaseType.ColumnNameLower)
		{
			return list.BaseType;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.CanReceiveEmail.ColumnNameLower)
		{
			return list.CanReceiveEmail;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.ContentTypes.ColumnNameLower)
		{
			return list.ContentTypes;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.ContentTypesEnabled.ColumnNameLower)
		{
			return list.ContentTypesEnabled;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.Created.ColumnNameLower)
		{
			return list.Created;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.CurrentChangeToken.ColumnNameLower)
		{
			return list.CurrentChangeToken;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.DefaultView.ColumnNameLower)
		{
			return list.DefaultView;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.DefaultViewUrl.ColumnNameLower)
		{
			return list.DefaultViewUrl;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.Description.ColumnNameLower)
		{
			return list.Description;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.Direction.ColumnNameLower)
		{
			return list.Direction;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.DraftVersionVisibility.ColumnNameLower)
		{
			return list.DraftVersionVisibility;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.EffectiveBasePermissions.ColumnNameLower)
		{
			return list.EffectiveBasePermissionsForUI;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.EmailAlias.ColumnNameLower)
		{
			return list.EmailAlias;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.EnableAssignToEmail.ColumnNameLower)
		{
			return list.EnableAssignToEmail;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.EnableAttachments.ColumnNameLower)
		{
			return list.EnableAttachments;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.EnableMinorVersions.ColumnNameLower)
		{
			return list.EnableMinorVersions;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.EnableModeration.ColumnNameLower)
		{
			return list.EnableModeration;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.EnableSyndication.ColumnNameLower)
		{
			return list.EnableSyndication;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.EnableVersioning.ColumnNameLower)
		{
			return list.EnableVersioning;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.EventReceivers.ColumnNameLower)
		{
			return list.EventReceivers;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.EventSinkAssembly.ColumnNameLower)
		{
			return list.EventSinkAssembly;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.EventSinkClass.ColumnNameLower)
		{
			return list.EventSinkClass;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.EventSinkData.ColumnNameLower)
		{
			return list.EventSinkData;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.ExcludeFromTemplate.ColumnNameLower)
		{
			return list.ExcludeFromTemplate;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.Fields.ColumnNameLower)
		{
			return list.Fields;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.FirstUniqueAncestor.ColumnNameLower)
		{
			return list.FirstUniqueAncestor;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.Flags.ColumnNameLower)
		{
			return list.Flags;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.ForceCheckout.ColumnNameLower)
		{
			return list.ForceCheckout;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.Forms.ColumnNameLower)
		{
			return list.Forms;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.HasExternalEmailHandler.ColumnNameLower)
		{
			return list.HasExternalEmailHandler;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.HasUniqueRoleAssignments.ColumnNameLower)
		{
			return list.HasUniqueRoleAssignments;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.Hidden.ColumnNameLower)
		{
			return list.Hidden;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.ID.ColumnNameLower)
		{
			return list.ID;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.ImageUrl.ColumnNameLower)
		{
			return list.ImageUrl;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.InternalName.ColumnNameLower)
		{
			return list.InternalName;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.ItemCount.ColumnNameLower)
		{
			return list.ItemCount;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.Items.ColumnNameLower)
		{
			return list.Items;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.LastItemDeletedDate.ColumnNameLower)
		{
			return list.LastItemDeletedDate;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.LastItemModifiedDate.ColumnNameLower)
		{
			return list.LastItemModifiedDate;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.Lists.ColumnNameLower)
		{
			return list.Lists;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.MultipleDataList.ColumnNameLower)
		{
			return list.MultipleDataList;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.OnQuickLaunch.ColumnNameLower)
		{
			return list.OnQuickLaunch;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.Ordered.ColumnNameLower)
		{
			return list.Ordered;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.ParentWeb.ColumnNameLower)
		{
			return list.ParentWeb;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.ParentWebUrl.ColumnNameLower)
		{
			return list.ParentWebUrl;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.Permissions.ColumnNameLower)
		{
			return list.Permissions;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.Properties.ColumnNameLower)
		{
			return list.Properties;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.PropertiesXml.ColumnNameLower)
		{
			return list.PropertiesXml;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.ReadSecurity.ColumnNameLower)
		{
			return list.ReadSecurity;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.ReusableAcl.ColumnNameLower)
		{
			return list.ReusableAcl;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.RoleAssignments.ColumnNameLower)
		{
			return list.RoleAssignments;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.RootFolder.ColumnNameLower)
		{
			return list.RootFolder;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.RootFolderUrl.ColumnNameLower)
		{
			return list.RootFolderUrl;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.SchemaXml.ColumnNameLower)
		{
			return list.SchemaXml;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.SendToLocationName.ColumnNameLower)
		{
			return list.SendToLocationName;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.SendToLocationUrl.ColumnNameLower)
		{
			return list.SendToLocationUrl;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.ShowUser.ColumnNameLower)
		{
			return list.ShowUser;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.Title.ColumnNameLower)
		{
			return list.Title;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.Version.ColumnNameLower)
		{
			return list.Version;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.Views.ColumnNameLower)
		{
			return list.Views;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.WorkflowAssociations.ColumnNameLower)
		{
			return list.WorkflowAssociations;
		}
		if (ColumnNameLower == SPDataSourceViewResultItem.SPListSystemProperties.WriteSecurity.ColumnNameLower)
		{
			return list.WriteSecurity;
		}
		throw new InvalidOperationException(SPResource.GetString("TheSpecifiedPropertyNameDoesNotExist", ColumnName));
	}

	/// <param name="component"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void ResetValue(object component)
	{
	}

	/// <param name="component"></param>
	/// <param name="value"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void SetValue(object component, object value)
	{
	}

	/// <param name="component"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override bool ShouldSerializeValue(object component)
	{
		return true;
	}
}
