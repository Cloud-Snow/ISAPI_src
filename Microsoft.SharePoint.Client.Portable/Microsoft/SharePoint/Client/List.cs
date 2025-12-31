using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using Microsoft.SharePoint.Client.Workflow;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.List", ServerTypeId = "{d89f0b18-614e-4b4a-bac0-fd6142b55448}")]
public class List : SecurableObject
{
	[Remote]
	public bool AllowContentTypes
	{
		get
		{
			CheckUninitializedProperty("AllowContentTypes");
			return (bool)base.ObjectData.Properties["AllowContentTypes"];
		}
	}

	[Remote]
	public int BaseTemplate
	{
		get
		{
			CheckUninitializedProperty("BaseTemplate");
			return (int)base.ObjectData.Properties["BaseTemplate"];
		}
	}

	[Remote]
	public BaseType BaseType
	{
		get
		{
			CheckUninitializedProperty("BaseType");
			return (BaseType)base.ObjectData.Properties["BaseType"];
		}
	}

	[Remote]
	public BrowserFileHandling BrowserFileHandling
	{
		get
		{
			CheckUninitializedProperty("BrowserFileHandling");
			return (BrowserFileHandling)base.ObjectData.Properties["BrowserFileHandling"];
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
	public bool ContentTypesEnabled
	{
		get
		{
			CheckUninitializedProperty("ContentTypesEnabled");
			return (bool)base.ObjectData.Properties["ContentTypesEnabled"];
		}
		set
		{
			base.ObjectData.Properties["ContentTypesEnabled"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ContentTypesEnabled", value));
			}
		}
	}

	[Remote]
	public bool CrawlNonDefaultViews
	{
		get
		{
			CheckUninitializedProperty("CrawlNonDefaultViews");
			return (bool)base.ObjectData.Properties["CrawlNonDefaultViews"];
		}
		set
		{
			base.ObjectData.Properties["CrawlNonDefaultViews"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CrawlNonDefaultViews", value));
			}
		}
	}

	[Remote]
	public CreatablesInfo CreatablesInfo
	{
		get
		{
			CreatablesInfo creatablesInfo;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("CreatablesInfo", out var value))
			{
				creatablesInfo = (CreatablesInfo)value;
			}
			else
			{
				creatablesInfo = new CreatablesInfo(base.Context, new ObjectPathProperty(base.Context, base.Path, "CreatablesInfo"));
				base.ObjectData.ClientObjectProperties["CreatablesInfo"] = creatablesInfo;
			}
			return creatablesInfo;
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
	public ListDataSource DataSource
	{
		get
		{
			CheckUninitializedProperty("DataSource");
			return (ListDataSource)base.ObjectData.Properties["DataSource"];
		}
	}

	[Remote]
	public Guid DefaultContentApprovalWorkflowId
	{
		get
		{
			CheckUninitializedProperty("DefaultContentApprovalWorkflowId");
			return (Guid)base.ObjectData.Properties["DefaultContentApprovalWorkflowId"];
		}
		set
		{
			base.ObjectData.Properties["DefaultContentApprovalWorkflowId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DefaultContentApprovalWorkflowId", value));
			}
		}
	}

	[Remote]
	public string DefaultDisplayFormUrl
	{
		get
		{
			CheckUninitializedProperty("DefaultDisplayFormUrl");
			return (string)base.ObjectData.Properties["DefaultDisplayFormUrl"];
		}
		set
		{
			if (base.Context.ValidateOnClient)
			{
				if (value == null)
				{
					throw ClientUtility.CreateArgumentNullException("value");
				}
				if (value != null && value.Length == 0)
				{
					throw ClientUtility.CreateArgumentException("value");
				}
			}
			base.ObjectData.Properties["DefaultDisplayFormUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DefaultDisplayFormUrl", value));
			}
		}
	}

	[Remote]
	public string DefaultEditFormUrl
	{
		get
		{
			CheckUninitializedProperty("DefaultEditFormUrl");
			return (string)base.ObjectData.Properties["DefaultEditFormUrl"];
		}
		set
		{
			if (base.Context.ValidateOnClient)
			{
				if (value == null)
				{
					throw ClientUtility.CreateArgumentNullException("value");
				}
				if (value != null && value.Length == 0)
				{
					throw ClientUtility.CreateArgumentException("value");
				}
			}
			base.ObjectData.Properties["DefaultEditFormUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DefaultEditFormUrl", value));
			}
		}
	}

	[Remote]
	public string DefaultNewFormUrl
	{
		get
		{
			CheckUninitializedProperty("DefaultNewFormUrl");
			return (string)base.ObjectData.Properties["DefaultNewFormUrl"];
		}
		set
		{
			if (base.Context.ValidateOnClient)
			{
				if (value == null)
				{
					throw ClientUtility.CreateArgumentNullException("value");
				}
				if (value != null && value.Length == 0)
				{
					throw ClientUtility.CreateArgumentException("value");
				}
			}
			base.ObjectData.Properties["DefaultNewFormUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DefaultNewFormUrl", value));
			}
		}
	}

	[Remote]
	public View DefaultView
	{
		get
		{
			View view;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("DefaultView", out var value))
			{
				view = (View)value;
			}
			else
			{
				view = new View(base.Context, new ObjectPathProperty(base.Context, base.Path, "DefaultView"));
				base.ObjectData.ClientObjectProperties["DefaultView"] = view;
			}
			return view;
		}
	}

	[Remote]
	public string DefaultViewUrl
	{
		get
		{
			CheckUninitializedProperty("DefaultViewUrl");
			return (string)base.ObjectData.Properties["DefaultViewUrl"];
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
			if (base.Context.ValidateOnClient && value == null)
			{
				throw ClientUtility.CreateArgumentNullException("value");
			}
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
	public string Direction
	{
		get
		{
			CheckUninitializedProperty("Direction");
			return (string)base.ObjectData.Properties["Direction"];
		}
		set
		{
			base.ObjectData.Properties["Direction"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Direction", value));
			}
		}
	}

	[Remote]
	public string DocumentTemplateUrl
	{
		get
		{
			CheckUninitializedProperty("DocumentTemplateUrl");
			return (string)base.ObjectData.Properties["DocumentTemplateUrl"];
		}
		set
		{
			if (base.Context.ValidateOnClient)
			{
				if (value != null && value.Length == 0)
				{
					throw ClientUtility.CreateArgumentException("value");
				}
				if (value != null && (!value.StartsWith("/", StringComparison.Ordinal) || !Uri.TryCreate(value, UriKind.Relative, out var _)))
				{
					throw ClientUtility.CreateArgumentException("value");
				}
			}
			base.ObjectData.Properties["DocumentTemplateUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DocumentTemplateUrl", value));
			}
		}
	}

	[Remote]
	public DraftVisibilityType DraftVersionVisibility
	{
		get
		{
			CheckUninitializedProperty("DraftVersionVisibility");
			return (DraftVisibilityType)base.ObjectData.Properties["DraftVersionVisibility"];
		}
		set
		{
			base.ObjectData.Properties["DraftVersionVisibility"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DraftVersionVisibility", value));
			}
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
	public BasePermissions EffectiveBasePermissionsForUI
	{
		get
		{
			CheckUninitializedProperty("EffectiveBasePermissionsForUI");
			return (BasePermissions)base.ObjectData.Properties["EffectiveBasePermissionsForUI"];
		}
	}

	[Remote]
	public bool EnableAttachments
	{
		get
		{
			CheckUninitializedProperty("EnableAttachments");
			return (bool)base.ObjectData.Properties["EnableAttachments"];
		}
		set
		{
			base.ObjectData.Properties["EnableAttachments"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EnableAttachments", value));
			}
		}
	}

	[Remote]
	public bool EnableFolderCreation
	{
		get
		{
			CheckUninitializedProperty("EnableFolderCreation");
			return (bool)base.ObjectData.Properties["EnableFolderCreation"];
		}
		set
		{
			base.ObjectData.Properties["EnableFolderCreation"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EnableFolderCreation", value));
			}
		}
	}

	[Remote]
	public bool EnableMinorVersions
	{
		get
		{
			CheckUninitializedProperty("EnableMinorVersions");
			return (bool)base.ObjectData.Properties["EnableMinorVersions"];
		}
		set
		{
			base.ObjectData.Properties["EnableMinorVersions"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EnableMinorVersions", value));
			}
		}
	}

	[Remote]
	public bool EnableModeration
	{
		get
		{
			CheckUninitializedProperty("EnableModeration");
			return (bool)base.ObjectData.Properties["EnableModeration"];
		}
		set
		{
			base.ObjectData.Properties["EnableModeration"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EnableModeration", value));
			}
		}
	}

	[Remote]
	public bool EnableVersioning
	{
		get
		{
			CheckUninitializedProperty("EnableVersioning");
			return (bool)base.ObjectData.Properties["EnableVersioning"];
		}
		set
		{
			base.ObjectData.Properties["EnableVersioning"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EnableVersioning", value));
			}
		}
	}

	[Remote]
	public string EntityTypeName
	{
		get
		{
			CheckUninitializedProperty("EntityTypeName");
			return (string)base.ObjectData.Properties["EntityTypeName"];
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
	public bool FileSavePostProcessingEnabled
	{
		get
		{
			CheckUninitializedProperty("FileSavePostProcessingEnabled");
			return (bool)base.ObjectData.Properties["FileSavePostProcessingEnabled"];
		}
	}

	[Remote]
	public bool ForceCheckout
	{
		get
		{
			CheckUninitializedProperty("ForceCheckout");
			return (bool)base.ObjectData.Properties["ForceCheckout"];
		}
		set
		{
			base.ObjectData.Properties["ForceCheckout"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ForceCheckout", value));
			}
		}
	}

	[Remote]
	public FormCollection Forms
	{
		get
		{
			FormCollection formCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Forms", out var value))
			{
				formCollection = (FormCollection)value;
			}
			else
			{
				formCollection = new FormCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Forms"));
				base.ObjectData.ClientObjectProperties["Forms"] = formCollection;
			}
			return formCollection;
		}
	}

	[Remote]
	public bool HasExternalDataSource
	{
		get
		{
			CheckUninitializedProperty("HasExternalDataSource");
			return (bool)base.ObjectData.Properties["HasExternalDataSource"];
		}
	}

	[Remote]
	public bool Hidden
	{
		get
		{
			CheckUninitializedProperty("Hidden");
			return (bool)base.ObjectData.Properties["Hidden"];
		}
		set
		{
			base.ObjectData.Properties["Hidden"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Hidden", value));
			}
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
	public string ImageUrl
	{
		get
		{
			CheckUninitializedProperty("ImageUrl");
			return (string)base.ObjectData.Properties["ImageUrl"];
		}
		set
		{
			if (base.Context.ValidateOnClient)
			{
				if (value == null)
				{
					throw ClientUtility.CreateArgumentNullException("value");
				}
				if (value != null && value.Length > 255)
				{
					throw ClientUtility.CreateArgumentException("value");
				}
			}
			base.ObjectData.Properties["ImageUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ImageUrl", value));
			}
		}
	}

	[Remote]
	public InformationRightsManagementSettings InformationRightsManagementSettings
	{
		get
		{
			InformationRightsManagementSettings informationRightsManagementSettings;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("InformationRightsManagementSettings", out var value))
			{
				informationRightsManagementSettings = (InformationRightsManagementSettings)value;
			}
			else
			{
				informationRightsManagementSettings = new InformationRightsManagementSettings(base.Context, new ObjectPathProperty(base.Context, base.Path, "InformationRightsManagementSettings"));
				base.ObjectData.ClientObjectProperties["InformationRightsManagementSettings"] = informationRightsManagementSettings;
			}
			return informationRightsManagementSettings;
		}
	}

	[Remote]
	public bool IrmEnabled
	{
		get
		{
			CheckUninitializedProperty("IrmEnabled");
			return (bool)base.ObjectData.Properties["IrmEnabled"];
		}
		set
		{
			base.ObjectData.Properties["IrmEnabled"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IrmEnabled", value));
			}
		}
	}

	[Remote]
	public bool IrmExpire
	{
		get
		{
			CheckUninitializedProperty("IrmExpire");
			return (bool)base.ObjectData.Properties["IrmExpire"];
		}
		set
		{
			base.ObjectData.Properties["IrmExpire"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IrmExpire", value));
			}
		}
	}

	[Remote]
	public bool IrmReject
	{
		get
		{
			CheckUninitializedProperty("IrmReject");
			return (bool)base.ObjectData.Properties["IrmReject"];
		}
		set
		{
			base.ObjectData.Properties["IrmReject"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IrmReject", value));
			}
		}
	}

	[Remote]
	public bool IsApplicationList
	{
		get
		{
			CheckUninitializedProperty("IsApplicationList");
			return (bool)base.ObjectData.Properties["IsApplicationList"];
		}
		set
		{
			base.ObjectData.Properties["IsApplicationList"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsApplicationList", value));
			}
		}
	}

	[Remote]
	public bool IsCatalog
	{
		get
		{
			CheckUninitializedProperty("IsCatalog");
			return (bool)base.ObjectData.Properties["IsCatalog"];
		}
	}

	[Remote]
	public bool IsPrivate
	{
		get
		{
			CheckUninitializedProperty("IsPrivate");
			return (bool)base.ObjectData.Properties["IsPrivate"];
		}
	}

	[Remote]
	public bool IsSiteAssetsLibrary
	{
		get
		{
			CheckUninitializedProperty("IsSiteAssetsLibrary");
			return (bool)base.ObjectData.Properties["IsSiteAssetsLibrary"];
		}
	}

	[Remote]
	public int ItemCount
	{
		get
		{
			CheckUninitializedProperty("ItemCount");
			return (int)base.ObjectData.Properties["ItemCount"];
		}
	}

	[Remote]
	public DateTime LastItemDeletedDate
	{
		get
		{
			CheckUninitializedProperty("LastItemDeletedDate");
			return (DateTime)base.ObjectData.Properties["LastItemDeletedDate"];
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
		set
		{
			base.ObjectData.Properties["LastItemModifiedDate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LastItemModifiedDate", value));
			}
		}
	}

	[Remote]
	public string ListItemEntityTypeFullName
	{
		get
		{
			CheckUninitializedProperty("ListItemEntityTypeFullName");
			return (string)base.ObjectData.Properties["ListItemEntityTypeFullName"];
		}
	}

	[Remote]
	public int MajorVersionLimit
	{
		get
		{
			CheckUninitializedProperty("MajorVersionLimit");
			return (int)base.ObjectData.Properties["MajorVersionLimit"];
		}
		set
		{
			base.ObjectData.Properties["MajorVersionLimit"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "MajorVersionLimit", value));
			}
		}
	}

	[Remote]
	public int MajorWithMinorVersionsLimit
	{
		get
		{
			CheckUninitializedProperty("MajorWithMinorVersionsLimit");
			return (int)base.ObjectData.Properties["MajorWithMinorVersionsLimit"];
		}
		set
		{
			base.ObjectData.Properties["MajorWithMinorVersionsLimit"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "MajorWithMinorVersionsLimit", value));
			}
		}
	}

	[Remote]
	public bool MultipleDataList
	{
		get
		{
			CheckUninitializedProperty("MultipleDataList");
			return (bool)base.ObjectData.Properties["MultipleDataList"];
		}
		set
		{
			base.ObjectData.Properties["MultipleDataList"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "MultipleDataList", value));
			}
		}
	}

	[Remote]
	public bool NoCrawl
	{
		get
		{
			CheckUninitializedProperty("NoCrawl");
			return (bool)base.ObjectData.Properties["NoCrawl"];
		}
		set
		{
			base.ObjectData.Properties["NoCrawl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "NoCrawl", value));
			}
		}
	}

	[Remote]
	public bool OnQuickLaunch
	{
		get
		{
			CheckUninitializedProperty("OnQuickLaunch");
			return (bool)base.ObjectData.Properties["OnQuickLaunch"];
		}
		set
		{
			base.ObjectData.Properties["OnQuickLaunch"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "OnQuickLaunch", value));
			}
		}
	}

	[Remote]
	public Web ParentWeb
	{
		get
		{
			Web web;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ParentWeb", out var value))
			{
				web = (Web)value;
			}
			else
			{
				web = new Web(base.Context, new ObjectPathProperty(base.Context, base.Path, "ParentWeb"));
				base.ObjectData.ClientObjectProperties["ParentWeb"] = web;
			}
			return web;
		}
	}

	[Remote]
	public string ParentWebUrl
	{
		get
		{
			CheckUninitializedProperty("ParentWebUrl");
			return (string)base.ObjectData.Properties["ParentWebUrl"];
		}
	}

	[Remote]
	public bool ParserDisabled
	{
		get
		{
			CheckUninitializedProperty("ParserDisabled");
			return (bool)base.ObjectData.Properties["ParserDisabled"];
		}
		set
		{
			base.ObjectData.Properties["ParserDisabled"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ParserDisabled", value));
			}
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
	public string SchemaXml
	{
		get
		{
			CheckUninitializedProperty("SchemaXml");
			return (string)base.ObjectData.Properties["SchemaXml"];
		}
	}

	[Remote]
	public bool ServerTemplateCanCreateFolders
	{
		get
		{
			CheckUninitializedProperty("ServerTemplateCanCreateFolders");
			return (bool)base.ObjectData.Properties["ServerTemplateCanCreateFolders"];
		}
	}

	[Remote]
	public Guid TemplateFeatureId
	{
		get
		{
			CheckUninitializedProperty("TemplateFeatureId");
			return (Guid)base.ObjectData.Properties["TemplateFeatureId"];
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
			if (base.Context.ValidateOnClient)
			{
				if (value == null)
				{
					throw ClientUtility.CreateArgumentNullException("value");
				}
				if (value != null && value.Length > 255)
				{
					throw ClientUtility.CreateArgumentException("value");
				}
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
	public string ValidationFormula
	{
		get
		{
			CheckUninitializedProperty("ValidationFormula");
			return (string)base.ObjectData.Properties["ValidationFormula"];
		}
		set
		{
			if (base.Context.ValidateOnClient)
			{
				if (value == null)
				{
					throw ClientUtility.CreateArgumentNullException("value");
				}
				if (value != null && value.Length > 1023)
				{
					throw ClientUtility.CreateArgumentException("value");
				}
			}
			base.ObjectData.Properties["ValidationFormula"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ValidationFormula", value));
			}
		}
	}

	[Remote]
	public string ValidationMessage
	{
		get
		{
			CheckUninitializedProperty("ValidationMessage");
			return (string)base.ObjectData.Properties["ValidationMessage"];
		}
		set
		{
			if (base.Context.ValidateOnClient)
			{
				if (value == null)
				{
					throw ClientUtility.CreateArgumentNullException("value");
				}
				if (value != null && value.Length > 1024)
				{
					throw ClientUtility.CreateArgumentException("value");
				}
			}
			base.ObjectData.Properties["ValidationMessage"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ValidationMessage", value));
			}
		}
	}

	[Remote]
	public ViewCollection Views
	{
		get
		{
			ViewCollection viewCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Views", out var value))
			{
				viewCollection = (ViewCollection)value;
			}
			else
			{
				viewCollection = new ViewCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Views"));
				base.ObjectData.ClientObjectProperties["Views"] = viewCollection;
			}
			return viewCollection;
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

	internal void InitFromCreationInformation(ListCreationInformation creation)
	{
		if (creation != null)
		{
			base.ObjectData.Properties["Description"] = creation.Description;
			base.ObjectData.Properties["TemplateFeatureId"] = creation.TemplateFeatureId;
			base.ObjectData.Properties["Title"] = creation.Title;
		}
	}

	public ListItem GetItemById(string id)
	{
		return GetItemByStringId(id);
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public List(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AllowContentTypes":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowContentTypes"] = reader.ReadBoolean();
			break;
		case "BaseTemplate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BaseTemplate"] = reader.ReadInt32();
			break;
		case "BaseType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BaseType"] = reader.ReadEnum<BaseType>();
			break;
		case "BrowserFileHandling":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BrowserFileHandling"] = reader.ReadEnum<BrowserFileHandling>();
			break;
		case "ContentTypes":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ContentTypes", ContentTypes, reader);
			ContentTypes.FromJson(reader);
			break;
		case "ContentTypesEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ContentTypesEnabled"] = reader.ReadBoolean();
			break;
		case "CrawlNonDefaultViews":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CrawlNonDefaultViews"] = reader.ReadBoolean();
			break;
		case "CreatablesInfo":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("CreatablesInfo", CreatablesInfo, reader);
			CreatablesInfo.FromJson(reader);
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
		case "DataSource":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DataSource"] = reader.Read<ListDataSource>();
			break;
		case "DefaultContentApprovalWorkflowId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultContentApprovalWorkflowId"] = reader.ReadGuid();
			break;
		case "DefaultDisplayFormUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultDisplayFormUrl"] = reader.ReadString();
			break;
		case "DefaultEditFormUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultEditFormUrl"] = reader.ReadString();
			break;
		case "DefaultNewFormUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultNewFormUrl"] = reader.ReadString();
			break;
		case "DefaultView":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("DefaultView", DefaultView, reader);
			DefaultView.FromJson(reader);
			break;
		case "DefaultViewUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultViewUrl"] = reader.ReadString();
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
		case "Direction":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Direction"] = reader.ReadString();
			break;
		case "DocumentTemplateUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DocumentTemplateUrl"] = reader.ReadString();
			break;
		case "DraftVersionVisibility":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DraftVersionVisibility"] = reader.ReadEnum<DraftVisibilityType>();
			break;
		case "EffectiveBasePermissions":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EffectiveBasePermissions"] = reader.Read<BasePermissions>();
			break;
		case "EffectiveBasePermissionsForUI":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EffectiveBasePermissionsForUI"] = reader.Read<BasePermissions>();
			break;
		case "EnableAttachments":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EnableAttachments"] = reader.ReadBoolean();
			break;
		case "EnableFolderCreation":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EnableFolderCreation"] = reader.ReadBoolean();
			break;
		case "EnableMinorVersions":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EnableMinorVersions"] = reader.ReadBoolean();
			break;
		case "EnableModeration":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EnableModeration"] = reader.ReadBoolean();
			break;
		case "EnableVersioning":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EnableVersioning"] = reader.ReadBoolean();
			break;
		case "EntityTypeName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EntityTypeName"] = reader.ReadString();
			break;
		case "EventReceivers":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("EventReceivers", EventReceivers, reader);
			EventReceivers.FromJson(reader);
			break;
		case "Fields":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Fields", Fields, reader);
			Fields.FromJson(reader);
			break;
		case "FileSavePostProcessingEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FileSavePostProcessingEnabled"] = reader.ReadBoolean();
			break;
		case "ForceCheckout":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ForceCheckout"] = reader.ReadBoolean();
			break;
		case "Forms":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Forms", Forms, reader);
			Forms.FromJson(reader);
			break;
		case "HasExternalDataSource":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HasExternalDataSource"] = reader.ReadBoolean();
			break;
		case "Hidden":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Hidden"] = reader.ReadBoolean();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "ImageUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ImageUrl"] = reader.ReadString();
			break;
		case "InformationRightsManagementSettings":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("InformationRightsManagementSettings", InformationRightsManagementSettings, reader);
			InformationRightsManagementSettings.FromJson(reader);
			break;
		case "IrmEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IrmEnabled"] = reader.ReadBoolean();
			break;
		case "IrmExpire":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IrmExpire"] = reader.ReadBoolean();
			break;
		case "IrmReject":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IrmReject"] = reader.ReadBoolean();
			break;
		case "IsApplicationList":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsApplicationList"] = reader.ReadBoolean();
			break;
		case "IsCatalog":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsCatalog"] = reader.ReadBoolean();
			break;
		case "IsPrivate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsPrivate"] = reader.ReadBoolean();
			break;
		case "IsSiteAssetsLibrary":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsSiteAssetsLibrary"] = reader.ReadBoolean();
			break;
		case "ItemCount":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ItemCount"] = reader.ReadInt32();
			break;
		case "LastItemDeletedDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LastItemDeletedDate"] = reader.ReadDateTime();
			break;
		case "LastItemModifiedDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LastItemModifiedDate"] = reader.ReadDateTime();
			break;
		case "ListItemEntityTypeFullName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ListItemEntityTypeFullName"] = reader.ReadString();
			break;
		case "MajorVersionLimit":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MajorVersionLimit"] = reader.ReadInt32();
			break;
		case "MajorWithMinorVersionsLimit":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MajorWithMinorVersionsLimit"] = reader.ReadInt32();
			break;
		case "MultipleDataList":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MultipleDataList"] = reader.ReadBoolean();
			break;
		case "NoCrawl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["NoCrawl"] = reader.ReadBoolean();
			break;
		case "OnQuickLaunch":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OnQuickLaunch"] = reader.ReadBoolean();
			break;
		case "ParentWeb":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ParentWeb", ParentWeb, reader);
			ParentWeb.FromJson(reader);
			break;
		case "ParentWebUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ParentWebUrl"] = reader.ReadString();
			break;
		case "ParserDisabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ParserDisabled"] = reader.ReadBoolean();
			break;
		case "RootFolder":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("RootFolder", RootFolder, reader);
			RootFolder.FromJson(reader);
			break;
		case "SchemaXml":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SchemaXml"] = reader.ReadString();
			break;
		case "ServerTemplateCanCreateFolders":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ServerTemplateCanCreateFolders"] = reader.ReadBoolean();
			break;
		case "TemplateFeatureId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TemplateFeatureId"] = reader.ReadGuid();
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
		case "UserCustomActions":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("UserCustomActions", UserCustomActions, reader);
			UserCustomActions.FromJson(reader);
			break;
		case "ValidationFormula":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ValidationFormula"] = reader.ReadString();
			break;
		case "ValidationMessage":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ValidationMessage"] = reader.ReadString();
			break;
		case "Views":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Views", Views, reader);
			Views.FromJson(reader);
			break;
		case "WorkflowAssociations":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("WorkflowAssociations", WorkflowAssociations, reader);
			WorkflowAssociations.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public ClientResult<string> SaveAsNewView(string oldName, string newName, bool privateView, string uri)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "SaveAsNewView", new object[4] { oldName, newName, privateView, uri });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<string> CreateDocumentAndGetEditLink(string fileName, string folderPath, int documentTemplateType)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "CreateDocumentAndGetEditLink", new object[3] { fileName, folderPath, documentTemplateType });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ListItem CreateDocument(string fileName, Folder targetFolder, DocumentTemplateType templateType)
	{
		ClientRuntimeContext context = base.Context;
		return new ListItem(context, new ObjectPathMethod(context, base.Path, "CreateDocument", new object[3] { fileName, targetFolder, templateType }));
	}

	[Remote]
	public ListItem CreateDocumentFromTemplateStream(string fileName, Folder targetFolder, string extension, Stream templateStream)
	{
		ClientRuntimeContext context = base.Context;
		return new ListItem(context, new ObjectPathMethod(context, base.Path, "CreateDocumentFromTemplateStream", new object[4] { fileName, targetFolder, extension, templateStream }));
	}

	[Remote]
	public ListItem CreateDocumentFromTemplateBytes(string fileName, Folder targetFolder, byte[] templateBytes, string extension)
	{
		ClientRuntimeContext context = base.Context;
		return new ListItem(context, new ObjectPathMethod(context, base.Path, "CreateDocumentFromTemplateBytes", new object[4] { fileName, targetFolder, templateBytes, extension }));
	}

	[Remote]
	public ListItem CreateDocumentFromTemplate(string fileName, Folder targetFolder, string templateUrl)
	{
		ClientRuntimeContext context = base.Context;
		return new ListItem(context, new ObjectPathMethod(context, base.Path, "CreateDocumentFromTemplate", new object[3] { fileName, targetFolder, templateUrl }));
	}

	[Remote]
	public ClientResult<string> GetSpecialFolderUrl(SpecialFolderType type, bool bForceCreate, Guid existingFolderGuid)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetSpecialFolderUrl", new object[3] { type, bForceCreate, existingFolderGuid });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<string> GetWebDavUrl(string sourceUrl)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetWebDavUrl", new object[1] { sourceUrl });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
	}

	[Remote]
	public View GetView(Guid viewGuid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, View> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetView", out var value))
		{
			dictionary = (Dictionary<Guid, View>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, View>();
			base.ObjectData.MethodReturnObjects["GetView"] = dictionary;
		}
		View value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(viewGuid, out value2))
		{
			return value2;
		}
		value2 = new View(context, new ObjectPathMethod(context, base.Path, "GetView", new object[1] { viewGuid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[viewGuid] = value2;
		}
		return value2;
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
	public ClientResult<Guid> Recycle()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Recycle", null);
		context.AddQuery(clientAction);
		ClientResult<Guid> clientResult = new ClientResult<Guid>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveFromParentCollection();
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
	public ListItemCollection GetItems(CamlQuery query)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (query == null)
			{
				throw ClientUtility.CreateArgumentNullException("query");
			}
			if (query != null && query.FolderServerRelativeUrl != null && (!query.FolderServerRelativeUrl.StartsWith("/", StringComparison.Ordinal) || !Uri.TryCreate(query.FolderServerRelativeUrl, UriKind.Relative, out var _)))
			{
				throw ClientUtility.CreateArgumentException("query.FolderServerRelativeUrl");
			}
		}
		return new ListItemCollection(context, new ObjectPathMethod(context, base.Path, "GetItems", new object[1] { query }));
	}

	[Remote]
	public ListItem GetItemById(int id)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<int, ListItem> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetItemById", out var value))
		{
			dictionary = (Dictionary<int, ListItem>)value;
		}
		else
		{
			dictionary = new Dictionary<int, ListItem>();
			base.ObjectData.MethodReturnObjects["GetItemById"] = dictionary;
		}
		ListItem value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(id, out value2))
		{
			return value2;
		}
		value2 = new ListItem(context, new ObjectPathMethod(context, base.Path, "GetItemById", new object[1] { id }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[id] = value2;
		}
		return value2;
	}

	[Remote]
	internal ListItem GetItemByStringId(string sId)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (sId == null)
			{
				throw ClientUtility.CreateArgumentNullException("sId");
			}
			if (sId != null && sId.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("sId");
			}
		}
		Dictionary<string, ListItem> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetItemByStringId", out var value))
		{
			dictionary = (Dictionary<string, ListItem>)value;
		}
		else
		{
			dictionary = new Dictionary<string, ListItem>();
			base.ObjectData.MethodReturnObjects["GetItemByStringId"] = dictionary;
		}
		ListItem value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(sId, out value2))
		{
			return value2;
		}
		value2 = new ListItem(context, new ObjectPathMethod(context, base.Path, "GetItemByStringId", new object[1] { sId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[sId] = value2;
		}
		return value2;
	}

	[Remote]
	public RelatedFieldCollection GetRelatedFields()
	{
		ClientRuntimeContext context = base.Context;
		return new RelatedFieldCollection(context, new ObjectPathMethod(context, base.Path, "GetRelatedFields", null));
	}

	[Remote]
	public ClientResult<string> RenderListFormData(int itemId, string formId, int mode)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && formId == null)
		{
			throw ClientUtility.CreateArgumentNullException("formId");
		}
		ClientAction clientAction = new ClientActionInvokeMethod(this, "RenderListFormData", new object[3] { itemId, formId, mode });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<string> RenderListData(string viewXml)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && viewXml == null)
		{
			throw ClientUtility.CreateArgumentNullException("viewXml");
		}
		ClientAction clientAction = new ClientActionInvokeMethod(this, "RenderListData", new object[1] { viewXml });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<Stream> RenderListDataAsStream(RenderListDataParameters parameters, RenderListDataOverrideParameters overrideParameters)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && parameters == null)
		{
			throw ClientUtility.CreateArgumentNullException("parameters");
		}
		ClientAction clientAction = new ClientActionInvokeMethod(this, "RenderListDataAsStream", new object[2] { parameters, overrideParameters });
		context.AddQuery(clientAction);
		ClientResult<Stream> clientResult = new ClientResult<Stream>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<Stream> RenderListFilterData(RenderListFilterDataParameters parameters)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "RenderListFilterData", new object[1] { parameters });
		context.AddQuery(clientAction);
		ClientResult<Stream> clientResult = new ClientResult<Stream>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<Stream> RenderListContextMenuData(RenderListContextMenuDataParameters parameters)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "RenderListContextMenuData", new object[1] { parameters });
		context.AddQuery(clientAction);
		ClientResult<Stream> clientResult = new ClientResult<Stream>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<int> ReserveListItemId()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ReserveListItemId", null);
		context.AddQuery(clientAction);
		ClientResult<int> clientResult = new ClientResult<int>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ListItem AddItem(ListItemCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && parameters != null && parameters.LeafName != null && parameters.LeafName.Length > 128)
		{
			throw ClientUtility.CreateArgumentException("parameters.LeafName");
		}
		ListItem listItem = new ListItem(context, new ObjectPathMethod(context, base.Path, "AddItem", new object[1] { parameters }));
		listItem.InitFromCreationInformation(parameters);
		return listItem;
	}
}
