using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Net;
using System.Xml;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.Client.Utilities;
using Microsoft.SharePoint.Client.Workflow;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.Web", ServerTypeId = "{a489add2-5d3a-4de8-9445-49259462dceb}")]
public class Web : SecurableObject
{
	[Remote]
	public bool AllowCreateDeclarativeWorkflowForCurrentUser
	{
		get
		{
			CheckUninitializedProperty("AllowCreateDeclarativeWorkflowForCurrentUser");
			return (bool)base.ObjectData.Properties["AllowCreateDeclarativeWorkflowForCurrentUser"];
		}
	}

	[Remote]
	public bool AllowDesignerForCurrentUser
	{
		get
		{
			CheckUninitializedProperty("AllowDesignerForCurrentUser");
			return (bool)base.ObjectData.Properties["AllowDesignerForCurrentUser"];
		}
	}

	[Remote]
	public bool AllowMasterPageEditingForCurrentUser
	{
		get
		{
			CheckUninitializedProperty("AllowMasterPageEditingForCurrentUser");
			return (bool)base.ObjectData.Properties["AllowMasterPageEditingForCurrentUser"];
		}
	}

	[Remote]
	public bool AllowRevertFromTemplateForCurrentUser
	{
		get
		{
			CheckUninitializedProperty("AllowRevertFromTemplateForCurrentUser");
			return (bool)base.ObjectData.Properties["AllowRevertFromTemplateForCurrentUser"];
		}
	}

	[Remote]
	public bool AllowRssFeeds
	{
		get
		{
			CheckUninitializedProperty("AllowRssFeeds");
			return (bool)base.ObjectData.Properties["AllowRssFeeds"];
		}
	}

	[Remote]
	public bool AllowSaveDeclarativeWorkflowAsTemplateForCurrentUser
	{
		get
		{
			CheckUninitializedProperty("AllowSaveDeclarativeWorkflowAsTemplateForCurrentUser");
			return (bool)base.ObjectData.Properties["AllowSaveDeclarativeWorkflowAsTemplateForCurrentUser"];
		}
	}

	[Remote]
	public bool AllowSavePublishDeclarativeWorkflowForCurrentUser
	{
		get
		{
			CheckUninitializedProperty("AllowSavePublishDeclarativeWorkflowForCurrentUser");
			return (bool)base.ObjectData.Properties["AllowSavePublishDeclarativeWorkflowForCurrentUser"];
		}
	}

	[Remote]
	public PropertyValues AllProperties
	{
		get
		{
			PropertyValues propertyValues;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("AllProperties", out var value))
			{
				propertyValues = (PropertyValues)value;
			}
			else
			{
				propertyValues = new PropertyValues(base.Context, new ObjectPathProperty(base.Context, base.Path, "AllProperties"));
				base.ObjectData.ClientObjectProperties["AllProperties"] = propertyValues;
			}
			return propertyValues;
		}
	}

	[Remote]
	public string AlternateCssUrl
	{
		get
		{
			CheckUninitializedProperty("AlternateCssUrl");
			return (string)base.ObjectData.Properties["AlternateCssUrl"];
		}
		set
		{
			base.ObjectData.Properties["AlternateCssUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AlternateCssUrl", value));
			}
		}
	}

	[Remote]
	public Guid AppInstanceId
	{
		get
		{
			CheckUninitializedProperty("AppInstanceId");
			return (Guid)base.ObjectData.Properties["AppInstanceId"];
		}
	}

	[Remote]
	public AppTileCollection AppTiles
	{
		get
		{
			AppTileCollection appTileCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("AppTiles", out var value))
			{
				appTileCollection = (AppTileCollection)value;
			}
			else
			{
				appTileCollection = new AppTileCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "AppTiles"));
				base.ObjectData.ClientObjectProperties["AppTiles"] = appTileCollection;
			}
			return appTileCollection;
		}
	}

	[Remote]
	public Group AssociatedMemberGroup
	{
		get
		{
			Group obj;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("AssociatedMemberGroup", out var value))
			{
				obj = (Group)value;
			}
			else
			{
				obj = new Group(base.Context, new ObjectPathProperty(base.Context, base.Path, "AssociatedMemberGroup"));
				base.ObjectData.ClientObjectProperties["AssociatedMemberGroup"] = obj;
			}
			return obj;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["AssociatedMemberGroup"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AssociatedMemberGroup", value));
			}
		}
	}

	[Remote]
	public Group AssociatedOwnerGroup
	{
		get
		{
			Group obj;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("AssociatedOwnerGroup", out var value))
			{
				obj = (Group)value;
			}
			else
			{
				obj = new Group(base.Context, new ObjectPathProperty(base.Context, base.Path, "AssociatedOwnerGroup"));
				base.ObjectData.ClientObjectProperties["AssociatedOwnerGroup"] = obj;
			}
			return obj;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["AssociatedOwnerGroup"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AssociatedOwnerGroup", value));
			}
		}
	}

	[Remote]
	public Group AssociatedVisitorGroup
	{
		get
		{
			Group obj;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("AssociatedVisitorGroup", out var value))
			{
				obj = (Group)value;
			}
			else
			{
				obj = new Group(base.Context, new ObjectPathProperty(base.Context, base.Path, "AssociatedVisitorGroup"));
				base.ObjectData.ClientObjectProperties["AssociatedVisitorGroup"] = obj;
			}
			return obj;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["AssociatedVisitorGroup"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AssociatedVisitorGroup", value));
			}
		}
	}

	[Remote]
	public ContentTypeCollection AvailableContentTypes
	{
		get
		{
			ContentTypeCollection contentTypeCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("AvailableContentTypes", out var value))
			{
				contentTypeCollection = (ContentTypeCollection)value;
			}
			else
			{
				contentTypeCollection = new ContentTypeCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "AvailableContentTypes"));
				base.ObjectData.ClientObjectProperties["AvailableContentTypes"] = contentTypeCollection;
			}
			return contentTypeCollection;
		}
	}

	[Remote]
	public FieldCollection AvailableFields
	{
		get
		{
			FieldCollection fieldCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("AvailableFields", out var value))
			{
				fieldCollection = (FieldCollection)value;
			}
			else
			{
				fieldCollection = new FieldCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "AvailableFields"));
				base.ObjectData.ClientObjectProperties["AvailableFields"] = fieldCollection;
			}
			return fieldCollection;
		}
	}

	[Remote]
	public short Configuration
	{
		get
		{
			CheckUninitializedProperty("Configuration");
			return (short)base.ObjectData.Properties["Configuration"];
		}
	}

	[Remote]
	public bool ContainsConfidentialInfo
	{
		get
		{
			CheckUninitializedProperty("ContainsConfidentialInfo");
			return (bool)base.ObjectData.Properties["ContainsConfidentialInfo"];
		}
		set
		{
			base.ObjectData.Properties["ContainsConfidentialInfo"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ContainsConfidentialInfo", value));
			}
		}
	}

	[Remote]
	public ContentTypeCollection ContentTypes
	{
		get
		{
			ContentTypeCollection contentTypeCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ContentTypes", out var value))
			{
				contentTypeCollection = (ContentTypeCollection)value;
			}
			else
			{
				contentTypeCollection = new ContentTypeCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "ContentTypes"));
				base.ObjectData.ClientObjectProperties["ContentTypes"] = contentTypeCollection;
			}
			return contentTypeCollection;
		}
	}

	[Remote]
	public DateTime Created
	{
		get
		{
			CheckUninitializedProperty("Created");
			return (DateTime)base.ObjectData.Properties["Created"];
		}
	}

	[Remote]
	public ChangeToken CurrentChangeToken
	{
		get
		{
			CheckUninitializedProperty("CurrentChangeToken");
			return (ChangeToken)base.ObjectData.Properties["CurrentChangeToken"];
		}
	}

	[Remote]
	public User CurrentUser
	{
		get
		{
			User user;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("CurrentUser", out var value))
			{
				user = (User)value;
			}
			else
			{
				user = new User(base.Context, new ObjectPathProperty(base.Context, base.Path, "CurrentUser"));
				base.ObjectData.ClientObjectProperties["CurrentUser"] = user;
			}
			return user;
		}
	}

	[Remote]
	public string CustomMasterUrl
	{
		get
		{
			CheckUninitializedProperty("CustomMasterUrl");
			return (string)base.ObjectData.Properties["CustomMasterUrl"];
		}
		set
		{
			base.ObjectData.Properties["CustomMasterUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CustomMasterUrl", value));
			}
		}
	}

	[Remote]
	public SPDataLeakagePreventionStatusInfo DataLeakagePreventionStatusInfo
	{
		get
		{
			SPDataLeakagePreventionStatusInfo sPDataLeakagePreventionStatusInfo;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("DataLeakagePreventionStatusInfo", out var value))
			{
				sPDataLeakagePreventionStatusInfo = (SPDataLeakagePreventionStatusInfo)value;
			}
			else
			{
				sPDataLeakagePreventionStatusInfo = new SPDataLeakagePreventionStatusInfo(base.Context, new ObjectPathProperty(base.Context, base.Path, "DataLeakagePreventionStatusInfo"));
				base.ObjectData.ClientObjectProperties["DataLeakagePreventionStatusInfo"] = sPDataLeakagePreventionStatusInfo;
			}
			return sPDataLeakagePreventionStatusInfo;
		}
	}

	[Remote]
	public string Description
	{
		get
		{
			CheckUninitializedProperty("Description");
			return (string)base.ObjectData.Properties["Description"];
		}
		set
		{
			base.ObjectData.Properties["Description"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Description", value));
			}
		}
	}

	[Remote]
	public UserResource DescriptionResource
	{
		get
		{
			UserResource userResource;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("DescriptionResource", out var value))
			{
				userResource = (UserResource)value;
			}
			else
			{
				userResource = new UserResource(base.Context, new ObjectPathProperty(base.Context, base.Path, "DescriptionResource"));
				base.ObjectData.ClientObjectProperties["DescriptionResource"] = userResource;
			}
			return userResource;
		}
	}

	[Remote]
	public string DesignerDownloadUrlForCurrentUser
	{
		get
		{
			CheckUninitializedProperty("DesignerDownloadUrlForCurrentUser");
			return (string)base.ObjectData.Properties["DesignerDownloadUrlForCurrentUser"];
		}
	}

	[Remote]
	public bool DocumentLibraryCalloutOfficeWebAppPreviewersDisabled
	{
		get
		{
			CheckUninitializedProperty("DocumentLibraryCalloutOfficeWebAppPreviewersDisabled");
			return (bool)base.ObjectData.Properties["DocumentLibraryCalloutOfficeWebAppPreviewersDisabled"];
		}
	}

	[Remote]
	public BasePermissions EffectiveBasePermissions
	{
		get
		{
			CheckUninitializedProperty("EffectiveBasePermissions");
			return (BasePermissions)base.ObjectData.Properties["EffectiveBasePermissions"];
		}
	}

	[Remote]
	public bool EnableMinimalDownload
	{
		get
		{
			CheckUninitializedProperty("EnableMinimalDownload");
			return (bool)base.ObjectData.Properties["EnableMinimalDownload"];
		}
		set
		{
			base.ObjectData.Properties["EnableMinimalDownload"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EnableMinimalDownload", value));
			}
		}
	}

	[Remote]
	public EventReceiverDefinitionCollection EventReceivers
	{
		get
		{
			EventReceiverDefinitionCollection eventReceiverDefinitionCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("EventReceivers", out var value))
			{
				eventReceiverDefinitionCollection = (EventReceiverDefinitionCollection)value;
			}
			else
			{
				eventReceiverDefinitionCollection = new EventReceiverDefinitionCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "EventReceivers"));
				base.ObjectData.ClientObjectProperties["EventReceivers"] = eventReceiverDefinitionCollection;
			}
			return eventReceiverDefinitionCollection;
		}
	}

	[Remote]
	public FeatureCollection Features
	{
		get
		{
			FeatureCollection featureCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Features", out var value))
			{
				featureCollection = (FeatureCollection)value;
			}
			else
			{
				featureCollection = new FeatureCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Features"));
				base.ObjectData.ClientObjectProperties["Features"] = featureCollection;
			}
			return featureCollection;
		}
	}

	[Remote]
	public FieldCollection Fields
	{
		get
		{
			FieldCollection fieldCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Fields", out var value))
			{
				fieldCollection = (FieldCollection)value;
			}
			else
			{
				fieldCollection = new FieldCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Fields"));
				base.ObjectData.ClientObjectProperties["Fields"] = fieldCollection;
			}
			return fieldCollection;
		}
	}

	[Remote]
	public FolderCollection Folders
	{
		get
		{
			FolderCollection folderCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Folders", out var value))
			{
				folderCollection = (FolderCollection)value;
			}
			else
			{
				folderCollection = new FolderCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Folders"));
				base.ObjectData.ClientObjectProperties["Folders"] = folderCollection;
			}
			return folderCollection;
		}
	}

	[Remote]
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public bool IsMultilingual
	{
		get
		{
			CheckUninitializedProperty("IsMultilingual");
			return (bool)base.ObjectData.Properties["IsMultilingual"];
		}
		set
		{
			base.ObjectData.Properties["IsMultilingual"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsMultilingual", value));
			}
		}
	}

	[Remote]
	public uint Language
	{
		get
		{
			CheckUninitializedProperty("Language");
			return (uint)base.ObjectData.Properties["Language"];
		}
	}

	[Remote]
	public DateTime LastItemModifiedDate
	{
		get
		{
			CheckUninitializedProperty("LastItemModifiedDate");
			return (DateTime)base.ObjectData.Properties["LastItemModifiedDate"];
		}
	}

	[Remote]
	public ListCollection Lists
	{
		get
		{
			ListCollection listCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Lists", out var value))
			{
				listCollection = (ListCollection)value;
			}
			else
			{
				listCollection = new ListCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Lists"));
				base.ObjectData.ClientObjectProperties["Lists"] = listCollection;
			}
			return listCollection;
		}
	}

	[Remote]
	public ListTemplateCollection ListTemplates
	{
		get
		{
			ListTemplateCollection listTemplateCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ListTemplates", out var value))
			{
				listTemplateCollection = (ListTemplateCollection)value;
			}
			else
			{
				listTemplateCollection = new ListTemplateCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "ListTemplates"));
				base.ObjectData.ClientObjectProperties["ListTemplates"] = listTemplateCollection;
			}
			return listTemplateCollection;
		}
	}

	[Remote]
	public string MasterUrl
	{
		get
		{
			CheckUninitializedProperty("MasterUrl");
			return (string)base.ObjectData.Properties["MasterUrl"];
		}
		set
		{
			base.ObjectData.Properties["MasterUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "MasterUrl", value));
			}
		}
	}

	[Remote]
	public bool MembersCanShare
	{
		get
		{
			CheckUninitializedProperty("MembersCanShare");
			return (bool)base.ObjectData.Properties["MembersCanShare"];
		}
		set
		{
			base.ObjectData.Properties["MembersCanShare"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "MembersCanShare", value));
			}
		}
	}

	[Remote]
	public Navigation Navigation
	{
		get
		{
			Navigation navigation;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Navigation", out var value))
			{
				navigation = (Navigation)value;
			}
			else
			{
				navigation = new Navigation(base.Context, new ObjectPathProperty(base.Context, base.Path, "Navigation"));
				base.ObjectData.ClientObjectProperties["Navigation"] = navigation;
			}
			return navigation;
		}
	}

	[Remote]
	public bool OverwriteTranslationsOnChange
	{
		get
		{
			CheckUninitializedProperty("OverwriteTranslationsOnChange");
			return (bool)base.ObjectData.Properties["OverwriteTranslationsOnChange"];
		}
		set
		{
			base.ObjectData.Properties["OverwriteTranslationsOnChange"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "OverwriteTranslationsOnChange", value));
			}
		}
	}

	[Remote]
	public WebInformation ParentWeb
	{
		get
		{
			WebInformation webInformation;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ParentWeb", out var value))
			{
				webInformation = (WebInformation)value;
			}
			else
			{
				webInformation = new WebInformation(base.Context, new ObjectPathProperty(base.Context, base.Path, "ParentWeb"));
				base.ObjectData.ClientObjectProperties["ParentWeb"] = webInformation;
			}
			return webInformation;
		}
	}

	[Remote]
	public PushNotificationSubscriberCollection PushNotificationSubscribers
	{
		get
		{
			PushNotificationSubscriberCollection pushNotificationSubscriberCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("PushNotificationSubscribers", out var value))
			{
				pushNotificationSubscriberCollection = (PushNotificationSubscriberCollection)value;
			}
			else
			{
				pushNotificationSubscriberCollection = new PushNotificationSubscriberCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "PushNotificationSubscribers"));
				base.ObjectData.ClientObjectProperties["PushNotificationSubscribers"] = pushNotificationSubscriberCollection;
			}
			return pushNotificationSubscriberCollection;
		}
	}

	[Remote]
	public bool QuickLaunchEnabled
	{
		get
		{
			CheckUninitializedProperty("QuickLaunchEnabled");
			return (bool)base.ObjectData.Properties["QuickLaunchEnabled"];
		}
		set
		{
			base.ObjectData.Properties["QuickLaunchEnabled"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "QuickLaunchEnabled", value));
			}
		}
	}

	[Remote]
	public RecycleBinItemCollection RecycleBin
	{
		get
		{
			RecycleBinItemCollection recycleBinItemCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("RecycleBin", out var value))
			{
				recycleBinItemCollection = (RecycleBinItemCollection)value;
			}
			else
			{
				recycleBinItemCollection = new RecycleBinItemCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "RecycleBin"));
				base.ObjectData.ClientObjectProperties["RecycleBin"] = recycleBinItemCollection;
			}
			return recycleBinItemCollection;
		}
	}

	[Remote]
	public bool RecycleBinEnabled
	{
		get
		{
			CheckUninitializedProperty("RecycleBinEnabled");
			return (bool)base.ObjectData.Properties["RecycleBinEnabled"];
		}
	}

	[Remote]
	public RegionalSettings RegionalSettings
	{
		get
		{
			RegionalSettings regionalSettings;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("RegionalSettings", out var value))
			{
				regionalSettings = (RegionalSettings)value;
			}
			else
			{
				regionalSettings = new RegionalSettings(base.Context, new ObjectPathProperty(base.Context, base.Path, "RegionalSettings"));
				base.ObjectData.ClientObjectProperties["RegionalSettings"] = regionalSettings;
			}
			return regionalSettings;
		}
	}

	[Remote]
	public string RequestAccessEmail
	{
		get
		{
			CheckUninitializedProperty("RequestAccessEmail");
			return (string)base.ObjectData.Properties["RequestAccessEmail"];
		}
		set
		{
			base.ObjectData.Properties["RequestAccessEmail"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RequestAccessEmail", value));
			}
		}
	}

	[Remote]
	public RoleDefinitionCollection RoleDefinitions
	{
		get
		{
			RoleDefinitionCollection roleDefinitionCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("RoleDefinitions", out var value))
			{
				roleDefinitionCollection = (RoleDefinitionCollection)value;
			}
			else
			{
				roleDefinitionCollection = new RoleDefinitionCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "RoleDefinitions"));
				base.ObjectData.ClientObjectProperties["RoleDefinitions"] = roleDefinitionCollection;
			}
			return roleDefinitionCollection;
		}
	}

	[Remote]
	public Folder RootFolder
	{
		get
		{
			Folder folder;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("RootFolder", out var value))
			{
				folder = (Folder)value;
			}
			else
			{
				folder = new Folder(base.Context, new ObjectPathProperty(base.Context, base.Path, "RootFolder"));
				base.ObjectData.ClientObjectProperties["RootFolder"] = folder;
			}
			return folder;
		}
	}

	[Remote]
	public bool SaveSiteAsTemplateEnabled
	{
		get
		{
			CheckUninitializedProperty("SaveSiteAsTemplateEnabled");
			return (bool)base.ObjectData.Properties["SaveSiteAsTemplateEnabled"];
		}
		set
		{
			base.ObjectData.Properties["SaveSiteAsTemplateEnabled"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "SaveSiteAsTemplateEnabled", value));
			}
		}
	}

	[Remote]
	public string ServerRelativeUrl
	{
		get
		{
			CheckUninitializedProperty("ServerRelativeUrl");
			return (string)base.ObjectData.Properties["ServerRelativeUrl"];
		}
		set
		{
			if (base.Context.ValidateOnClient && value == null)
			{
				throw ClientUtility.CreateArgumentNullException("value");
			}
			base.ObjectData.Properties["ServerRelativeUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ServerRelativeUrl", value));
			}
		}
	}

	[Remote]
	public bool ShowUrlStructureForCurrentUser
	{
		get
		{
			CheckUninitializedProperty("ShowUrlStructureForCurrentUser");
			return (bool)base.ObjectData.Properties["ShowUrlStructureForCurrentUser"];
		}
	}

	[Remote]
	public GroupCollection SiteGroups
	{
		get
		{
			GroupCollection groupCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("SiteGroups", out var value))
			{
				groupCollection = (GroupCollection)value;
			}
			else
			{
				groupCollection = new GroupCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "SiteGroups"));
				base.ObjectData.ClientObjectProperties["SiteGroups"] = groupCollection;
			}
			return groupCollection;
		}
	}

	[Remote]
	public string SiteLogoUrl
	{
		get
		{
			CheckUninitializedProperty("SiteLogoUrl");
			return (string)base.ObjectData.Properties["SiteLogoUrl"];
		}
		set
		{
			base.ObjectData.Properties["SiteLogoUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "SiteLogoUrl", value));
			}
		}
	}

	[Remote]
	public List SiteUserInfoList
	{
		get
		{
			List list;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("SiteUserInfoList", out var value))
			{
				list = (List)value;
			}
			else
			{
				list = new List(base.Context, new ObjectPathProperty(base.Context, base.Path, "SiteUserInfoList"));
				base.ObjectData.ClientObjectProperties["SiteUserInfoList"] = list;
			}
			return list;
		}
	}

	[Remote]
	public UserCollection SiteUsers
	{
		get
		{
			UserCollection userCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("SiteUsers", out var value))
			{
				userCollection = (UserCollection)value;
			}
			else
			{
				userCollection = new UserCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "SiteUsers"));
				base.ObjectData.ClientObjectProperties["SiteUsers"] = userCollection;
			}
			return userCollection;
		}
	}

	[Remote]
	public IEnumerable<int> SupportedUILanguageIds
	{
		get
		{
			CheckUninitializedProperty("SupportedUILanguageIds");
			return (IEnumerable<int>)base.ObjectData.Properties["SupportedUILanguageIds"];
		}
	}

	[Remote]
	public bool SyndicationEnabled
	{
		get
		{
			CheckUninitializedProperty("SyndicationEnabled");
			return (bool)base.ObjectData.Properties["SyndicationEnabled"];
		}
		set
		{
			base.ObjectData.Properties["SyndicationEnabled"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "SyndicationEnabled", value));
			}
		}
	}

	[Remote]
	public ThemeInfo ThemeInfo
	{
		get
		{
			ThemeInfo themeInfo;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ThemeInfo", out var value))
			{
				themeInfo = (ThemeInfo)value;
			}
			else
			{
				themeInfo = new ThemeInfo(base.Context, new ObjectPathProperty(base.Context, base.Path, "ThemeInfo"));
				base.ObjectData.ClientObjectProperties["ThemeInfo"] = themeInfo;
			}
			return themeInfo;
		}
	}

	[Remote]
	public bool ThirdPartyMdmEnabled
	{
		get
		{
			CheckUninitializedProperty("ThirdPartyMdmEnabled");
			return (bool)base.ObjectData.Properties["ThirdPartyMdmEnabled"];
		}
	}

	[Remote]
	public string Title
	{
		get
		{
			CheckUninitializedProperty("Title");
			return (string)base.ObjectData.Properties["Title"];
		}
		set
		{
			if (base.Context.ValidateOnClient && value != null && value.Length > 255)
			{
				throw ClientUtility.CreateArgumentException("value");
			}
			base.ObjectData.Properties["Title"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Title", value));
			}
		}
	}

	[Remote]
	public UserResource TitleResource
	{
		get
		{
			UserResource userResource;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("TitleResource", out var value))
			{
				userResource = (UserResource)value;
			}
			else
			{
				userResource = new UserResource(base.Context, new ObjectPathProperty(base.Context, base.Path, "TitleResource"));
				base.ObjectData.ClientObjectProperties["TitleResource"] = userResource;
			}
			return userResource;
		}
	}

	[Remote]
	public bool TreeViewEnabled
	{
		get
		{
			CheckUninitializedProperty("TreeViewEnabled");
			return (bool)base.ObjectData.Properties["TreeViewEnabled"];
		}
		set
		{
			base.ObjectData.Properties["TreeViewEnabled"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TreeViewEnabled", value));
			}
		}
	}

	[Remote]
	public int UIVersion
	{
		get
		{
			CheckUninitializedProperty("UIVersion");
			return (int)base.ObjectData.Properties["UIVersion"];
		}
		set
		{
			base.ObjectData.Properties["UIVersion"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "UIVersion", value));
			}
		}
	}

	[Remote]
	public bool UIVersionConfigurationEnabled
	{
		get
		{
			CheckUninitializedProperty("UIVersionConfigurationEnabled");
			return (bool)base.ObjectData.Properties["UIVersionConfigurationEnabled"];
		}
		set
		{
			base.ObjectData.Properties["UIVersionConfigurationEnabled"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "UIVersionConfigurationEnabled", value));
			}
		}
	}

	[Remote]
	public string Url
	{
		get
		{
			CheckUninitializedProperty("Url");
			return (string)base.ObjectData.Properties["Url"];
		}
	}

	[Remote]
	public UserCustomActionCollection UserCustomActions
	{
		get
		{
			UserCustomActionCollection userCustomActionCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("UserCustomActions", out var value))
			{
				userCustomActionCollection = (UserCustomActionCollection)value;
			}
			else
			{
				userCustomActionCollection = new UserCustomActionCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "UserCustomActions"));
				base.ObjectData.ClientObjectProperties["UserCustomActions"] = userCustomActionCollection;
			}
			return userCustomActionCollection;
		}
	}

	[Remote]
	public WebCollection Webs
	{
		get
		{
			WebCollection webCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Webs", out var value))
			{
				webCollection = (WebCollection)value;
			}
			else
			{
				webCollection = new WebCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Webs"));
				base.ObjectData.ClientObjectProperties["Webs"] = webCollection;
			}
			return webCollection;
		}
	}

	[Remote]
	public string WebTemplate
	{
		get
		{
			CheckUninitializedProperty("WebTemplate");
			return (string)base.ObjectData.Properties["WebTemplate"];
		}
	}

	[Remote]
	public WorkflowAssociationCollection WorkflowAssociations
	{
		get
		{
			WorkflowAssociationCollection workflowAssociationCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("WorkflowAssociations", out var value))
			{
				workflowAssociationCollection = (WorkflowAssociationCollection)value;
			}
			else
			{
				workflowAssociationCollection = new WorkflowAssociationCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "WorkflowAssociations"));
				base.ObjectData.ClientObjectProperties["WorkflowAssociations"] = workflowAssociationCollection;
			}
			return workflowAssociationCollection;
		}
	}

	[Remote]
	public WorkflowTemplateCollection WorkflowTemplates
	{
		get
		{
			WorkflowTemplateCollection workflowTemplateCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("WorkflowTemplates", out var value))
			{
				workflowTemplateCollection = (WorkflowTemplateCollection)value;
			}
			else
			{
				workflowTemplateCollection = new WorkflowTemplateCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "WorkflowTemplates"));
				base.ObjectData.ClientObjectProperties["WorkflowTemplates"] = workflowTemplateCollection;
			}
			return workflowTemplateCollection;
		}
	}

	internal void InitFromCreationInformation(WebCreationInformation creation)
	{
		if (creation != null)
		{
			base.ObjectData.Properties["Description"] = creation.Description;
			base.ObjectData.Properties["Title"] = creation.Title;
		}
	}

	public static Uri WebUrlFromPageUrlDirect(ClientContext context, Uri pageFullUrl)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (pageFullUrl == null)
		{
			throw new ArgumentNullException("pageFullUrl");
		}
		if (context.HasPendingRequest)
		{
			throw new ClientRequestException(Resources.GetString("NoDirectRequest"));
		}
		ClientResult<string> webUrlFromPageUrl = GetWebUrlFromPageUrl(context, pageFullUrl.ToString());
		context.ExecuteQuery();
		return new Uri(webUrlFromPageUrl.Value);
	}

	public static Uri WebUrlFromFolderUrlDirect(ClientContext context, Uri folderFullUrl)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (folderFullUrl == null)
		{
			throw new ArgumentNullException("folderFullUrl");
		}
		if (!folderFullUrl.IsAbsoluteUri)
		{
			throw ClientUtility.CreateArgumentException("folderFullUrl");
		}
		string text = folderFullUrl.AbsoluteUri;
		if (!text.EndsWith("/", StringComparison.Ordinal))
		{
			text += "/";
		}
		text += "_api/contextinfo";
		WebRequestExecutor webRequestExecutor = context.WebRequestExecutorFactory.CreateWebRequestExecutor(context, text);
		webRequestExecutor.RequestMethod = "POST";
		webRequestExecutor.RequestContentType = "application/xml";
		context.FireExecutingWebRequestEventInternal(new WebRequestEventArgs(webRequestExecutor));
		if (context.AuthenticationMode == ClientAuthenticationMode.Default)
		{
			webRequestExecutor.RequestHeaders["X-RequestForceAuthentication"] = "true";
		}
		webRequestExecutor.GetRequestStream().Close();
		try
		{
			webRequestExecutor.Execute();
		}
		catch (WebException webEx)
		{
			string text2 = TryExtractODataError(webEx);
			if (string.IsNullOrEmpty(text2))
			{
				throw;
			}
			throw new ClientRequestException(Resources.GetString("CannotContactSiteWithDetails", folderFullUrl, text2));
		}
		if (webRequestExecutor.StatusCode != HttpStatusCode.OK || webRequestExecutor.ResponseContentType.IndexOf("xml", StringComparison.OrdinalIgnoreCase) < 0)
		{
			throw new ClientRequestException(Resources.GetString("CannotContactSite", folderFullUrl.ToString()));
		}
		using StreamReader reader = new StreamReader(webRequestExecutor.GetResponseStream());
		XmlDocument xmlDocument = SPClientUtility.LoadXml(reader);
		XmlNode xmlNode = xmlDocument.SelectSingleNode("d:GetContextWebInformation/d:WebFullUrl", SPClientUtility.ODataNamespaceManager);
		if (xmlNode == null)
		{
			throw new ClientRequestException(Resources.GetString("CannotContactSite", folderFullUrl.ToString()));
		}
		Uri uri = new Uri(xmlNode.InnerText);
		if (!uri.IsAbsoluteUri)
		{
			throw new ClientRequestException(Resources.GetString("CannotContactSite", folderFullUrl.ToString()));
		}
		return uri;
	}

	private static string TryExtractODataError(WebException webEx)
	{
		try
		{
			if (webEx.Response is HttpWebResponse { StatusCode: HttpStatusCode.InternalServerError } httpWebResponse && httpWebResponse.ContentType.IndexOf("xml", StringComparison.OrdinalIgnoreCase) >= 0)
			{
				using StreamReader reader = new StreamReader(httpWebResponse.GetResponseStream());
				XmlDocument xmlDocument = SPClientUtility.LoadXml(reader);
				XmlNode xmlNode = xmlDocument.SelectSingleNode("m:error/m:message", SPClientUtility.ODataNamespaceManager);
				if (xmlNode != null)
				{
					return xmlNode.InnerText;
				}
			}
		}
		catch (WebException)
		{
		}
		catch (XmlException)
		{
		}
		return null;
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Web(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		switch (peekedName)
		{
		case "AllowCreateDeclarativeWorkflowForCurrentUser":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowCreateDeclarativeWorkflowForCurrentUser"] = reader.ReadBoolean();
			break;
		case "AllowDesignerForCurrentUser":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowDesignerForCurrentUser"] = reader.ReadBoolean();
			break;
		case "AllowMasterPageEditingForCurrentUser":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowMasterPageEditingForCurrentUser"] = reader.ReadBoolean();
			break;
		case "AllowRevertFromTemplateForCurrentUser":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowRevertFromTemplateForCurrentUser"] = reader.ReadBoolean();
			break;
		case "AllowRssFeeds":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowRssFeeds"] = reader.ReadBoolean();
			break;
		case "AllowSaveDeclarativeWorkflowAsTemplateForCurrentUser":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowSaveDeclarativeWorkflowAsTemplateForCurrentUser"] = reader.ReadBoolean();
			break;
		case "AllowSavePublishDeclarativeWorkflowForCurrentUser":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowSavePublishDeclarativeWorkflowForCurrentUser"] = reader.ReadBoolean();
			break;
		case "AllProperties":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("AllProperties", AllProperties, reader);
			AllProperties.FromJson(reader);
			break;
		case "AlternateCssUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AlternateCssUrl"] = reader.ReadString();
			break;
		case "AppInstanceId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AppInstanceId"] = reader.ReadGuid();
			break;
		case "AppTiles":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("AppTiles", AppTiles, reader);
			AppTiles.FromJson(reader);
			break;
		case "AssociatedMemberGroup":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("AssociatedMemberGroup", AssociatedMemberGroup, reader);
			AssociatedMemberGroup.FromJson(reader);
			break;
		case "AssociatedOwnerGroup":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("AssociatedOwnerGroup", AssociatedOwnerGroup, reader);
			AssociatedOwnerGroup.FromJson(reader);
			break;
		case "AssociatedVisitorGroup":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("AssociatedVisitorGroup", AssociatedVisitorGroup, reader);
			AssociatedVisitorGroup.FromJson(reader);
			break;
		case "AvailableContentTypes":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("AvailableContentTypes", AvailableContentTypes, reader);
			AvailableContentTypes.FromJson(reader);
			break;
		case "AvailableFields":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("AvailableFields", AvailableFields, reader);
			AvailableFields.FromJson(reader);
			break;
		case "Configuration":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Configuration"] = reader.ReadInt16();
			break;
		case "ContainsConfidentialInfo":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ContainsConfidentialInfo"] = reader.ReadBoolean();
			break;
		case "ContentTypes":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ContentTypes", ContentTypes, reader);
			ContentTypes.FromJson(reader);
			break;
		case "Created":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Created"] = reader.ReadDateTime();
			break;
		case "CurrentChangeToken":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CurrentChangeToken"] = reader.Read<ChangeToken>();
			break;
		case "CurrentUser":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("CurrentUser", CurrentUser, reader);
			CurrentUser.FromJson(reader);
			break;
		case "CustomMasterUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CustomMasterUrl"] = reader.ReadString();
			break;
		case "DataLeakagePreventionStatusInfo":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("DataLeakagePreventionStatusInfo", DataLeakagePreventionStatusInfo, reader);
			DataLeakagePreventionStatusInfo.FromJson(reader);
			break;
		case "Description":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Description"] = reader.ReadString();
			break;
		case "DescriptionResource":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("DescriptionResource", DescriptionResource, reader);
			DescriptionResource.FromJson(reader);
			break;
		case "DesignerDownloadUrlForCurrentUser":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DesignerDownloadUrlForCurrentUser"] = reader.ReadString();
			break;
		case "DocumentLibraryCalloutOfficeWebAppPreviewersDisabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DocumentLibraryCalloutOfficeWebAppPreviewersDisabled"] = reader.ReadBoolean();
			break;
		case "EffectiveBasePermissions":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EffectiveBasePermissions"] = reader.Read<BasePermissions>();
			break;
		case "EnableMinimalDownload":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EnableMinimalDownload"] = reader.ReadBoolean();
			break;
		case "EventReceivers":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("EventReceivers", EventReceivers, reader);
			EventReceivers.FromJson(reader);
			break;
		case "Features":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Features", Features, reader);
			Features.FromJson(reader);
			break;
		case "Fields":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Fields", Fields, reader);
			Fields.FromJson(reader);
			break;
		case "Folders":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Folders", Folders, reader);
			Folders.FromJson(reader);
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "IsMultilingual":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsMultilingual"] = reader.ReadBoolean();
			break;
		case "Language":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Language"] = reader.ReadUInt32();
			break;
		case "LastItemModifiedDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LastItemModifiedDate"] = reader.ReadDateTime();
			break;
		case "Lists":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Lists", Lists, reader);
			Lists.FromJson(reader);
			break;
		case "ListTemplates":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ListTemplates", ListTemplates, reader);
			ListTemplates.FromJson(reader);
			break;
		case "MasterUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MasterUrl"] = reader.ReadString();
			break;
		case "MembersCanShare":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MembersCanShare"] = reader.ReadBoolean();
			break;
		case "Navigation":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Navigation", Navigation, reader);
			Navigation.FromJson(reader);
			break;
		case "OverwriteTranslationsOnChange":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OverwriteTranslationsOnChange"] = reader.ReadBoolean();
			break;
		case "ParentWeb":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ParentWeb", ParentWeb, reader);
			ParentWeb.FromJson(reader);
			break;
		case "PushNotificationSubscribers":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("PushNotificationSubscribers", PushNotificationSubscribers, reader);
			PushNotificationSubscribers.FromJson(reader);
			break;
		case "QuickLaunchEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["QuickLaunchEnabled"] = reader.ReadBoolean();
			break;
		case "RecycleBin":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("RecycleBin", RecycleBin, reader);
			RecycleBin.FromJson(reader);
			break;
		case "RecycleBinEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RecycleBinEnabled"] = reader.ReadBoolean();
			break;
		case "RegionalSettings":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("RegionalSettings", RegionalSettings, reader);
			RegionalSettings.FromJson(reader);
			break;
		case "RequestAccessEmail":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RequestAccessEmail"] = reader.ReadString();
			break;
		case "RoleDefinitions":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("RoleDefinitions", RoleDefinitions, reader);
			RoleDefinitions.FromJson(reader);
			break;
		case "RootFolder":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("RootFolder", RootFolder, reader);
			RootFolder.FromJson(reader);
			break;
		case "SaveSiteAsTemplateEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SaveSiteAsTemplateEnabled"] = reader.ReadBoolean();
			break;
		case "ServerRelativeUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ServerRelativeUrl"] = reader.ReadString();
			break;
		case "ShowUrlStructureForCurrentUser":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ShowUrlStructureForCurrentUser"] = reader.ReadBoolean();
			break;
		case "SiteGroups":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("SiteGroups", SiteGroups, reader);
			SiteGroups.FromJson(reader);
			break;
		case "SiteLogoUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SiteLogoUrl"] = reader.ReadString();
			break;
		case "SiteUserInfoList":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("SiteUserInfoList", SiteUserInfoList, reader);
			SiteUserInfoList.FromJson(reader);
			break;
		case "SiteUsers":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("SiteUsers", SiteUsers, reader);
			SiteUsers.FromJson(reader);
			break;
		case "SupportedUILanguageIds":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SupportedUILanguageIds"] = reader.ReadList<int>();
			break;
		case "SyndicationEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SyndicationEnabled"] = reader.ReadBoolean();
			break;
		case "ThemeInfo":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ThemeInfo", ThemeInfo, reader);
			ThemeInfo.FromJson(reader);
			break;
		case "ThirdPartyMdmEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ThirdPartyMdmEnabled"] = reader.ReadBoolean();
			break;
		case "Title":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Title"] = reader.ReadString();
			break;
		case "TitleResource":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("TitleResource", TitleResource, reader);
			TitleResource.FromJson(reader);
			break;
		case "TreeViewEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TreeViewEnabled"] = reader.ReadBoolean();
			break;
		case "UIVersion":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UIVersion"] = reader.ReadInt32();
			break;
		case "UIVersionConfigurationEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UIVersionConfigurationEnabled"] = reader.ReadBoolean();
			break;
		case "Url":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Url"] = reader.ReadString();
			break;
		case "UserCustomActions":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("UserCustomActions", UserCustomActions, reader);
			UserCustomActions.FromJson(reader);
			break;
		case "Webs":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Webs", Webs, reader);
			Webs.FromJson(reader);
			break;
		case "WebTemplate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WebTemplate"] = reader.ReadString();
			break;
		case "WorkflowAssociations":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("WorkflowAssociations", WorkflowAssociations, reader);
			WorkflowAssociations.FromJson(reader);
			break;
		case "WorkflowTemplates":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("WorkflowTemplates", WorkflowTemplates, reader);
			WorkflowTemplates.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public ClientResult<BasePermissions> GetUserEffectivePermissions(string userName)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && userName == null)
		{
			throw ClientUtility.CreateArgumentNullException("userName");
		}
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetUserEffectivePermissions", new object[1] { userName });
		context.AddQuery(clientAction);
		ClientResult<BasePermissions> clientResult = new ClientResult<BasePermissions>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public PushNotificationSubscriber RegisterPushNotificationSubscriber(Guid deviceAppInstanceId, string serviceToken)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (serviceToken == null)
			{
				throw ClientUtility.CreateArgumentNullException("serviceToken");
			}
			if (serviceToken != null && serviceToken.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("serviceToken");
			}
		}
		return new PushNotificationSubscriber(context, new ObjectPathMethod(context, base.Path, "RegisterPushNotificationSubscriber", new object[2] { deviceAppInstanceId, serviceToken }));
	}

	[Remote]
	public void UnregisterPushNotificationSubscriber(Guid deviceAppInstanceId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UnregisterPushNotificationSubscriber", new object[1] { deviceAppInstanceId });
		context.AddQuery(query);
	}

	[Remote]
	public PushNotificationSubscriberCollection GetPushNotificationSubscribersByArgs(string customArgs)
	{
		ClientRuntimeContext context = base.Context;
		return new PushNotificationSubscriberCollection(context, new ObjectPathMethod(context, base.Path, "GetPushNotificationSubscribersByArgs", new object[1] { customArgs }));
	}

	[Remote]
	public PushNotificationSubscriberCollection GetPushNotificationSubscribersByUser(string userName)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (userName == null)
			{
				throw ClientUtility.CreateArgumentNullException("userName");
			}
			if (userName != null && userName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("userName");
			}
		}
		return new PushNotificationSubscriberCollection(context, new ObjectPathMethod(context, base.Path, "GetPushNotificationSubscribersByUser", new object[1] { userName }));
	}

	[Remote]
	public ClientResult<bool> DoesPushNotificationSubscriberExist(Guid deviceAppInstanceId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "DoesPushNotificationSubscriberExist", new object[1] { deviceAppInstanceId });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public PushNotificationSubscriber GetPushNotificationSubscriber(Guid deviceAppInstanceId)
	{
		ClientRuntimeContext context = base.Context;
		return new PushNotificationSubscriber(context, new ObjectPathMethod(context, base.Path, "GetPushNotificationSubscriber", new object[1] { deviceAppInstanceId }));
	}

	[Remote]
	public User GetUserById(int userId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<int, User> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetUserById", out var value))
		{
			dictionary = (Dictionary<int, User>)value;
		}
		else
		{
			dictionary = new Dictionary<int, User>();
			base.ObjectData.MethodReturnObjects["GetUserById"] = dictionary;
		}
		User value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(userId, out value2))
		{
			return value2;
		}
		value2 = new User(context, new ObjectPathMethod(context, base.Path, "GetUserById", new object[1] { userId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[userId] = value2;
		}
		return value2;
	}

	[Remote]
	public ClientResult<bool> DoesUserHavePermissions(BasePermissions permissionMask)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && permissionMask == null)
		{
			throw ClientUtility.CreateArgumentNullException("permissionMask");
		}
		ClientAction clientAction = new ClientActionInvokeMethod(this, "DoesUserHavePermissions", new object[1] { permissionMask });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ChangeCollection GetChanges(ChangeQuery query)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && query == null)
		{
			throw ClientUtility.CreateArgumentNullException("query");
		}
		return new ChangeCollection(context, new ObjectPathMethod(context, base.Path, "GetChanges", new object[1] { query }));
	}

	[Remote]
	public static SharingResult ShareObject(ClientRuntimeContext context, string url, string peoplePickerInput, string roleValue, int groupId, bool propagateAcl, bool sendEmail, bool includeAnonymousLinkInEmail, string emailSubject, string emailBody)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new SharingResult(context, new ObjectPathStaticMethod(context, "{a489add2-5d3a-4de8-9445-49259462dceb}", "ShareObject", new object[9] { url, peoplePickerInput, roleValue, groupId, propagateAcl, sendEmail, includeAnonymousLinkInEmail, emailSubject, emailBody }));
	}

	[Remote]
	public static SharingResult ForwardObjectLink(ClientRuntimeContext context, string url, string peoplePickerInput, string emailSubject, string emailBody)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new SharingResult(context, new ObjectPathStaticMethod(context, "{a489add2-5d3a-4de8-9445-49259462dceb}", "ForwardObjectLink", new object[4] { url, peoplePickerInput, emailSubject, emailBody }));
	}

	[Remote]
	public static SharingResult UnshareObject(ClientRuntimeContext context, string url)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new SharingResult(context, new ObjectPathStaticMethod(context, "{a489add2-5d3a-4de8-9445-49259462dceb}", "UnshareObject", new object[1] { url }));
	}

	[Remote]
	public static ObjectSharingSettings GetObjectSharingSettings(ClientRuntimeContext context, string objectUrl, int groupId, bool useSimplifiedRoles)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new ObjectSharingSettings(context, new ObjectPathStaticMethod(context, "{a489add2-5d3a-4de8-9445-49259462dceb}", "GetObjectSharingSettings", new object[3] { objectUrl, groupId, useSimplifiedRoles }));
	}

	[Remote]
	public static ClientResult<string> CreateAnonymousLink(ClientRuntimeContext context, string url, bool isEditLink)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{a489add2-5d3a-4de8-9445-49259462dceb}", "CreateAnonymousLink", new object[2] { url, isEditLink });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<string> CreateAnonymousLinkWithExpiration(ClientRuntimeContext context, string url, bool isEditLink, string expirationString)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{a489add2-5d3a-4de8-9445-49259462dceb}", "CreateAnonymousLinkWithExpiration", new object[3] { url, isEditLink, expirationString });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static void DeleteAllAnonymousLinksForObject(ClientRuntimeContext context, string url)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{a489add2-5d3a-4de8-9445-49259462dceb}", "DeleteAllAnonymousLinksForObject", new object[1] { url });
		context.AddQuery(query);
	}

	[Remote]
	public static void DeleteAnonymousLinkForObject(ClientRuntimeContext context, string url, bool isEditLink)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{a489add2-5d3a-4de8-9445-49259462dceb}", "DeleteAnonymousLinkForObject", new object[2] { url, isEditLink });
		context.AddQuery(query);
	}

	[Remote]
	public static ClientResult<string> CreateOrganizationSharingLink(ClientRuntimeContext context, string url, bool isEditLink)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{a489add2-5d3a-4de8-9445-49259462dceb}", "CreateOrganizationSharingLink", new object[2] { url, isEditLink });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static void DestroyOrganizationSharingLink(ClientRuntimeContext context, string url, bool isEditLink)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{a489add2-5d3a-4de8-9445-49259462dceb}", "DestroyOrganizationSharingLink", new object[2] { url, isEditLink });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<string> MapToIcon(string fileName, string progId, IconSize size)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "MapToIcon", new object[3] { fileName, progId, size });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<string> GetWebUrlFromPageUrl(ClientRuntimeContext context, string pageFullUrl)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient && pageFullUrl != null && !Uri.TryCreate(pageFullUrl, UriKind.Absolute, out var _))
		{
			throw ClientUtility.CreateArgumentException("pageFullUrl");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{a489add2-5d3a-4de8-9445-49259462dceb}", "GetWebUrlFromPageUrl", new object[1] { pageFullUrl });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public File GetFileById(Guid uniqueId)
	{
		ClientRuntimeContext context = base.Context;
		return new File(context, new ObjectPathMethod(context, base.Path, "GetFileById", new object[1] { uniqueId }));
	}

	[Remote]
	public Folder GetFolderById(Guid uniqueId)
	{
		ClientRuntimeContext context = base.Context;
		return new Folder(context, new ObjectPathMethod(context, base.Path, "GetFolderById", new object[1] { uniqueId }));
	}

	[Remote]
	public File GetFileByLinkingUrl(string linkingUrl)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && linkingUrl == null)
		{
			throw ClientUtility.CreateArgumentNullException("linkingUrl");
		}
		return new File(context, new ObjectPathMethod(context, base.Path, "GetFileByLinkingUrl", new object[1] { linkingUrl }));
	}

	[Remote]
	public File GetFileByGuestUrl(string guestUrl)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && guestUrl == null)
		{
			throw ClientUtility.CreateArgumentNullException("guestUrl");
		}
		return new File(context, new ObjectPathMethod(context, base.Path, "GetFileByGuestUrl", new object[1] { guestUrl }));
	}

	[Remote]
	public Folder GetFolderByServerRelativeUrl(string serverRelativeUrl)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && serverRelativeUrl == null)
		{
			throw ClientUtility.CreateArgumentNullException("serverRelativeUrl");
		}
		Dictionary<string, Folder> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetFolderByServerRelativeUrl", out var value))
		{
			dictionary = (Dictionary<string, Folder>)value;
		}
		else
		{
			dictionary = new Dictionary<string, Folder>(StringComparer.OrdinalIgnoreCase);
			base.ObjectData.MethodReturnObjects["GetFolderByServerRelativeUrl"] = dictionary;
		}
		Folder value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(serverRelativeUrl, out value2))
		{
			return value2;
		}
		value2 = new Folder(context, new ObjectPathMethod(context, base.Path, "GetFolderByServerRelativeUrl", new object[1] { serverRelativeUrl }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[serverRelativeUrl] = value2;
		}
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(value2.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, value2);
		context.AddQuery(objectIdentityQuery);
		return value2;
	}

	[Remote]
	public List GetList(string strUrl)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, List> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetList", out var value))
		{
			dictionary = (Dictionary<string, List>)value;
		}
		else
		{
			dictionary = new Dictionary<string, List>();
			base.ObjectData.MethodReturnObjects["GetList"] = dictionary;
		}
		List value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(strUrl, out value2))
		{
			return value2;
		}
		value2 = new List(context, new ObjectPathMethod(context, base.Path, "GetList", new object[1] { strUrl }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[strUrl] = value2;
		}
		return value2;
	}

	[Remote]
	public Entity GetEntity(string @namespace, string name)
	{
		ClientRuntimeContext context = base.Context;
		return new Entity(context, new ObjectPathMethod(context, base.Path, "GetEntity", new object[2] { @namespace, name }));
	}

	[Remote]
	public AppBdcCatalog GetAppBdcCatalogForAppInstance(Guid appInstanceId)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && appInstanceId == Guid.Empty)
		{
			throw ClientUtility.CreateArgumentException("appInstanceId");
		}
		return new AppBdcCatalog(context, new ObjectPathMethod(context, base.Path, "GetAppBdcCatalogForAppInstance", new object[1] { appInstanceId }));
	}

	[Remote]
	public AppBdcCatalog GetAppBdcCatalog()
	{
		ClientRuntimeContext context = base.Context;
		return new AppBdcCatalog(context, new ObjectPathMethod(context, base.Path, "GetAppBdcCatalog", null));
	}

	[Remote]
	public WebCollection GetSubwebsForCurrentUser(SubwebQuery query)
	{
		ClientRuntimeContext context = base.Context;
		return new WebCollection(context, new ObjectPathMethod(context, base.Path, "GetSubwebsForCurrentUser", new object[1] { query }));
	}

	[Remote]
	public WebTemplateCollection GetAvailableWebTemplates(uint lcid, bool doIncludeCrossLanguage)
	{
		ClientRuntimeContext context = base.Context;
		return new WebTemplateCollection(context, new ObjectPathMethod(context, base.Path, "GetAvailableWebTemplates", new object[2] { lcid, doIncludeCrossLanguage }));
	}

	[Remote]
	public List GetCatalog(int typeCatalog)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<int, List> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetCatalog", out var value))
		{
			dictionary = (Dictionary<int, List>)value;
		}
		else
		{
			dictionary = new Dictionary<int, List>();
			base.ObjectData.MethodReturnObjects["GetCatalog"] = dictionary;
		}
		List value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(typeCatalog, out value2))
		{
			return value2;
		}
		value2 = new List(context, new ObjectPathMethod(context, base.Path, "GetCatalog", new object[1] { typeCatalog }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[typeCatalog] = value2;
		}
		return value2;
	}

	[Remote]
	public void ApplyWebTemplate(string webTemplate)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "ApplyWebTemplate", new object[1] { webTemplate });
		context.AddQuery(query);
	}

	[Remote]
	public void DeleteObject()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteObject", null);
		context.AddQuery(query);
		RemoveFromParentCollection();
	}

	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
	}

	[Remote]
	public File GetFileByServerRelativeUrl(string serverRelativeUrl)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (serverRelativeUrl == null)
			{
				throw ClientUtility.CreateArgumentNullException("serverRelativeUrl");
			}
			if (serverRelativeUrl != null && serverRelativeUrl.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("serverRelativeUrl");
			}
		}
		Dictionary<string, File> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetFileByServerRelativeUrl", out var value))
		{
			dictionary = (Dictionary<string, File>)value;
		}
		else
		{
			dictionary = new Dictionary<string, File>(StringComparer.OrdinalIgnoreCase);
			base.ObjectData.MethodReturnObjects["GetFileByServerRelativeUrl"] = dictionary;
		}
		File value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(serverRelativeUrl, out value2))
		{
			return value2;
		}
		value2 = new File(context, new ObjectPathMethod(context, base.Path, "GetFileByServerRelativeUrl", new object[1] { serverRelativeUrl }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[serverRelativeUrl] = value2;
		}
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(value2.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, value2);
		context.AddQuery(objectIdentityQuery);
		return value2;
	}

	[Remote]
	public static IList<DocumentLibraryInformation> GetDocumentLibraries(ClientRuntimeContext context, string webFullUrl)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient && webFullUrl != null && !Uri.TryCreate(webFullUrl, UriKind.Absolute, out var _))
		{
			throw ClientUtility.CreateArgumentException("webFullUrl");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{a489add2-5d3a-4de8-9445-49259462dceb}", "GetDocumentLibraries", new object[1] { webFullUrl });
		context.AddQuery(clientAction);
		IList<DocumentLibraryInformation> list = new List<DocumentLibraryInformation>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<DocumentLibraryInformation>(list));
		return list;
	}

	[Remote]
	public List DefaultDocumentLibrary()
	{
		ClientRuntimeContext context = base.Context;
		return new List(context, new ObjectPathMethod(context, base.Path, "DefaultDocumentLibrary", null));
	}

	[Remote]
	public AppInstance GetAppInstanceById(Guid appInstanceId)
	{
		ClientRuntimeContext context = base.Context;
		return new AppInstance(context, new ObjectPathMethod(context, base.Path, "GetAppInstanceById", new object[1] { appInstanceId }));
	}

	[Remote]
	public ClientObjectList<AppInstance> GetAppInstancesByProductId(Guid productId)
	{
		ClientRuntimeContext context = base.Context;
		return new ClientObjectList<AppInstance>(context, new ObjectPathMethod(context, base.Path, "GetAppInstancesByProductId", new object[1] { productId }));
	}

	[Remote]
	public AppInstance LoadAndInstallAppInSpecifiedLocale(Stream appPackageStream, int installationLocaleLCID)
	{
		ClientRuntimeContext context = base.Context;
		AppInstance appInstance = new AppInstance(context, new ObjectPathMethod(context, base.Path, "LoadAndInstallAppInSpecifiedLocale", new object[2] { appPackageStream, installationLocaleLCID }));
		appInstance.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(appInstance.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, appInstance);
		context.AddQuery(objectIdentityQuery);
		return appInstance;
	}

	[Remote]
	public AppInstance LoadApp(Stream appPackageStream, int installationLocaleLCID)
	{
		ClientRuntimeContext context = base.Context;
		AppInstance appInstance = new AppInstance(context, new ObjectPathMethod(context, base.Path, "LoadApp", new object[2] { appPackageStream, installationLocaleLCID }));
		appInstance.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(appInstance.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, appInstance);
		context.AddQuery(objectIdentityQuery);
		return appInstance;
	}

	[Remote]
	public AppInstance LoadAndInstallApp(Stream appPackageStream)
	{
		ClientRuntimeContext context = base.Context;
		return new AppInstance(context, new ObjectPathMethod(context, base.Path, "LoadAndInstallApp", new object[1] { appPackageStream }));
	}

	[Remote]
	public User EnsureUser(string logonName)
	{
		ClientRuntimeContext context = base.Context;
		return new User(context, new ObjectPathMethod(context, base.Path, "EnsureUser", new object[1] { logonName }));
	}

	[Remote]
	public void ApplyTheme(string colorPaletteUrl, string fontSchemeUrl, string backgroundImageUrl, bool shareGenerated)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (colorPaletteUrl == null)
			{
				throw ClientUtility.CreateArgumentNullException("colorPaletteUrl");
			}
			if (colorPaletteUrl != null && colorPaletteUrl.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("colorPaletteUrl");
			}
			if (colorPaletteUrl != null && (!colorPaletteUrl.StartsWith("/", StringComparison.Ordinal) || !Uri.TryCreate(colorPaletteUrl, UriKind.Relative, out var _)))
			{
				throw ClientUtility.CreateArgumentException("colorPaletteUrl");
			}
			if (fontSchemeUrl != null && (!fontSchemeUrl.StartsWith("/", StringComparison.Ordinal) || !Uri.TryCreate(fontSchemeUrl, UriKind.Relative, out var _)))
			{
				throw ClientUtility.CreateArgumentException("fontSchemeUrl");
			}
			if (backgroundImageUrl != null && (!backgroundImageUrl.StartsWith("/", StringComparison.Ordinal) || !Uri.TryCreate(backgroundImageUrl, UriKind.Relative, out var _)))
			{
				throw ClientUtility.CreateArgumentException("backgroundImageUrl");
			}
		}
		ClientAction query = new ClientActionInvokeMethod(this, "ApplyTheme", new object[4] { colorPaletteUrl, fontSchemeUrl, backgroundImageUrl, shareGenerated });
		context.AddQuery(query);
	}

	[Remote]
	public void IncrementSiteClientTag()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "IncrementSiteClientTag", null);
		context.AddQuery(query);
	}

	[Remote]
	public void AddSupportedUILanguage(int lcid)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "AddSupportedUILanguage", new object[1] { lcid });
		context.AddQuery(query);
	}

	[Remote]
	public void RemoveSupportedUILanguage(int lcid)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "RemoveSupportedUILanguage", new object[1] { lcid });
		context.AddQuery(query);
	}
}
