using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client.SiteHealth;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.Site", ServerTypeId = "{e1bb82e8-0d1e-4e52-b90c-684802ab4ef6}")]
public class Site : ClientObject
{
	[Remote]
	public bool AllowCreateDeclarativeWorkflow
	{
		get
		{
			CheckUninitializedProperty("AllowCreateDeclarativeWorkflow");
			return (bool)base.ObjectData.Properties["AllowCreateDeclarativeWorkflow"];
		}
		set
		{
			base.ObjectData.Properties["AllowCreateDeclarativeWorkflow"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AllowCreateDeclarativeWorkflow", value));
			}
		}
	}

	[Remote]
	public bool AllowDesigner
	{
		get
		{
			CheckUninitializedProperty("AllowDesigner");
			return (bool)base.ObjectData.Properties["AllowDesigner"];
		}
		set
		{
			base.ObjectData.Properties["AllowDesigner"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AllowDesigner", value));
			}
		}
	}

	[Remote]
	public bool AllowMasterPageEditing
	{
		get
		{
			CheckUninitializedProperty("AllowMasterPageEditing");
			return (bool)base.ObjectData.Properties["AllowMasterPageEditing"];
		}
		set
		{
			base.ObjectData.Properties["AllowMasterPageEditing"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AllowMasterPageEditing", value));
			}
		}
	}

	[Remote]
	public bool AllowRevertFromTemplate
	{
		get
		{
			CheckUninitializedProperty("AllowRevertFromTemplate");
			return (bool)base.ObjectData.Properties["AllowRevertFromTemplate"];
		}
		set
		{
			base.ObjectData.Properties["AllowRevertFromTemplate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AllowRevertFromTemplate", value));
			}
		}
	}

	[Remote]
	public bool AllowSaveDeclarativeWorkflowAsTemplate
	{
		get
		{
			CheckUninitializedProperty("AllowSaveDeclarativeWorkflowAsTemplate");
			return (bool)base.ObjectData.Properties["AllowSaveDeclarativeWorkflowAsTemplate"];
		}
		set
		{
			base.ObjectData.Properties["AllowSaveDeclarativeWorkflowAsTemplate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AllowSaveDeclarativeWorkflowAsTemplate", value));
			}
		}
	}

	[Remote]
	public bool AllowSavePublishDeclarativeWorkflow
	{
		get
		{
			CheckUninitializedProperty("AllowSavePublishDeclarativeWorkflow");
			return (bool)base.ObjectData.Properties["AllowSavePublishDeclarativeWorkflow"];
		}
		set
		{
			base.ObjectData.Properties["AllowSavePublishDeclarativeWorkflow"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AllowSavePublishDeclarativeWorkflow", value));
			}
		}
	}

	[Remote]
	public bool AllowSelfServiceUpgrade
	{
		get
		{
			CheckUninitializedProperty("AllowSelfServiceUpgrade");
			return (bool)base.ObjectData.Properties["AllowSelfServiceUpgrade"];
		}
		set
		{
			base.ObjectData.Properties["AllowSelfServiceUpgrade"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AllowSelfServiceUpgrade", value));
			}
		}
	}

	[Remote]
	public bool AllowSelfServiceUpgradeEvaluation
	{
		get
		{
			CheckUninitializedProperty("AllowSelfServiceUpgradeEvaluation");
			return (bool)base.ObjectData.Properties["AllowSelfServiceUpgradeEvaluation"];
		}
		set
		{
			base.ObjectData.Properties["AllowSelfServiceUpgradeEvaluation"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AllowSelfServiceUpgradeEvaluation", value));
			}
		}
	}

	[Remote]
	public Audit Audit
	{
		get
		{
			Audit audit;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Audit", out var value))
			{
				audit = (Audit)value;
			}
			else
			{
				audit = new Audit(base.Context, new ObjectPathProperty(base.Context, base.Path, "Audit"));
				base.ObjectData.ClientObjectProperties["Audit"] = audit;
			}
			return audit;
		}
	}

	[Remote]
	public int AuditLogTrimmingRetention
	{
		get
		{
			CheckUninitializedProperty("AuditLogTrimmingRetention");
			return (int)base.ObjectData.Properties["AuditLogTrimmingRetention"];
		}
		set
		{
			base.ObjectData.Properties["AuditLogTrimmingRetention"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AuditLogTrimmingRetention", value));
			}
		}
	}

	[Remote]
	public bool CanUpgrade
	{
		get
		{
			CheckUninitializedProperty("CanUpgrade");
			return (bool)base.ObjectData.Properties["CanUpgrade"];
		}
	}

	[Remote]
	public int CompatibilityLevel
	{
		get
		{
			CheckUninitializedProperty("CompatibilityLevel");
			return (int)base.ObjectData.Properties["CompatibilityLevel"];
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
	public bool ExternalSharingTipsEnabled
	{
		get
		{
			CheckUninitializedProperty("ExternalSharingTipsEnabled");
			return (bool)base.ObjectData.Properties["ExternalSharingTipsEnabled"];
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
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public string LockIssue
	{
		get
		{
			CheckUninitializedProperty("LockIssue");
			return (string)base.ObjectData.Properties["LockIssue"];
		}
	}

	[Remote]
	public uint MaxItemsPerThrottledOperation
	{
		get
		{
			CheckUninitializedProperty("MaxItemsPerThrottledOperation");
			return (uint)base.ObjectData.Properties["MaxItemsPerThrottledOperation"];
		}
	}

	[Remote]
	public bool NeedsB2BUpgrade
	{
		get
		{
			CheckUninitializedProperty("NeedsB2BUpgrade");
			return (bool)base.ObjectData.Properties["NeedsB2BUpgrade"];
		}
		set
		{
			base.ObjectData.Properties["NeedsB2BUpgrade"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "NeedsB2BUpgrade", value));
			}
		}
	}

	[Remote]
	public User Owner
	{
		get
		{
			User user;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Owner", out var value))
			{
				user = (User)value;
			}
			else
			{
				user = new User(base.Context, new ObjectPathProperty(base.Context, base.Path, "Owner"));
				base.ObjectData.ClientObjectProperties["Owner"] = user;
			}
			return user;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["Owner"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Owner", value));
			}
		}
	}

	[Remote]
	public string PrimaryUri
	{
		get
		{
			CheckUninitializedProperty("PrimaryUri");
			return (string)base.ObjectData.Properties["PrimaryUri"];
		}
	}

	[Remote]
	public bool ReadOnly
	{
		get
		{
			CheckUninitializedProperty("ReadOnly");
			return (bool)base.ObjectData.Properties["ReadOnly"];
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
	public string RequiredDesignerVersion
	{
		get
		{
			CheckUninitializedProperty("RequiredDesignerVersion");
			return (string)base.ObjectData.Properties["RequiredDesignerVersion"];
		}
	}

	[Remote]
	public Web RootWeb
	{
		get
		{
			Web web;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("RootWeb", out var value))
			{
				web = (Web)value;
			}
			else
			{
				web = new Web(base.Context, new ObjectPathProperty(base.Context, base.Path, "RootWeb"));
				base.ObjectData.ClientObjectProperties["RootWeb"] = web;
			}
			return web;
		}
	}

	[Remote]
	public SandboxedCodeActivationCapabilities SandboxedCodeActivationCapability
	{
		get
		{
			CheckUninitializedProperty("SandboxedCodeActivationCapability");
			return (SandboxedCodeActivationCapabilities)base.ObjectData.Properties["SandboxedCodeActivationCapability"];
		}
		set
		{
			base.ObjectData.Properties["SandboxedCodeActivationCapability"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "SandboxedCodeActivationCapability", value));
			}
		}
	}

	[Remote]
	public User SecondaryContact
	{
		get
		{
			User user;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("SecondaryContact", out var value))
			{
				user = (User)value;
			}
			else
			{
				user = new User(base.Context, new ObjectPathProperty(base.Context, base.Path, "SecondaryContact"));
				base.ObjectData.ClientObjectProperties["SecondaryContact"] = user;
			}
			return user;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["SecondaryContact"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "SecondaryContact", value));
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
	}

	[Remote]
	public bool ShareByEmailEnabled
	{
		get
		{
			CheckUninitializedProperty("ShareByEmailEnabled");
			return (bool)base.ObjectData.Properties["ShareByEmailEnabled"];
		}
		set
		{
			base.ObjectData.Properties["ShareByEmailEnabled"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ShareByEmailEnabled", value));
			}
		}
	}

	[Remote]
	public bool ShareByLinkEnabled
	{
		get
		{
			CheckUninitializedProperty("ShareByLinkEnabled");
			return (bool)base.ObjectData.Properties["ShareByLinkEnabled"];
		}
	}

	[Remote]
	public bool ShowUrlStructure
	{
		get
		{
			CheckUninitializedProperty("ShowUrlStructure");
			return (bool)base.ObjectData.Properties["ShowUrlStructure"];
		}
		set
		{
			base.ObjectData.Properties["ShowUrlStructure"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ShowUrlStructure", value));
			}
		}
	}

	[Remote]
	public bool TrimAuditLog
	{
		get
		{
			CheckUninitializedProperty("TrimAuditLog");
			return (bool)base.ObjectData.Properties["TrimAuditLog"];
		}
		set
		{
			base.ObjectData.Properties["TrimAuditLog"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TrimAuditLog", value));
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
	public UpgradeInfo UpgradeInfo
	{
		get
		{
			CheckUninitializedProperty("UpgradeInfo");
			return (UpgradeInfo)base.ObjectData.Properties["UpgradeInfo"];
		}
	}

	[Remote]
	public DateTime UpgradeReminderDate
	{
		get
		{
			CheckUninitializedProperty("UpgradeReminderDate");
			return (DateTime)base.ObjectData.Properties["UpgradeReminderDate"];
		}
	}

	[Remote]
	public bool UpgradeScheduled
	{
		get
		{
			CheckUninitializedProperty("UpgradeScheduled");
			return (bool)base.ObjectData.Properties["UpgradeScheduled"];
		}
		set
		{
			base.ObjectData.Properties["UpgradeScheduled"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "UpgradeScheduled", value));
			}
		}
	}

	[Remote]
	public DateTime UpgradeScheduledDate
	{
		get
		{
			CheckUninitializedProperty("UpgradeScheduledDate");
			return (DateTime)base.ObjectData.Properties["UpgradeScheduledDate"];
		}
		set
		{
			base.ObjectData.Properties["UpgradeScheduledDate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "UpgradeScheduledDate", value));
			}
		}
	}

	[Remote]
	public bool Upgrading
	{
		get
		{
			CheckUninitializedProperty("Upgrading");
			return (bool)base.ObjectData.Properties["Upgrading"];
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
	public UsageInfo Usage
	{
		get
		{
			CheckUninitializedProperty("Usage");
			return (UsageInfo)base.ObjectData.Properties["Usage"];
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

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Site(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AllowCreateDeclarativeWorkflow":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowCreateDeclarativeWorkflow"] = reader.ReadBoolean();
			break;
		case "AllowDesigner":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowDesigner"] = reader.ReadBoolean();
			break;
		case "AllowMasterPageEditing":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowMasterPageEditing"] = reader.ReadBoolean();
			break;
		case "AllowRevertFromTemplate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowRevertFromTemplate"] = reader.ReadBoolean();
			break;
		case "AllowSaveDeclarativeWorkflowAsTemplate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowSaveDeclarativeWorkflowAsTemplate"] = reader.ReadBoolean();
			break;
		case "AllowSavePublishDeclarativeWorkflow":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowSavePublishDeclarativeWorkflow"] = reader.ReadBoolean();
			break;
		case "AllowSelfServiceUpgrade":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowSelfServiceUpgrade"] = reader.ReadBoolean();
			break;
		case "AllowSelfServiceUpgradeEvaluation":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowSelfServiceUpgradeEvaluation"] = reader.ReadBoolean();
			break;
		case "Audit":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Audit", Audit, reader);
			Audit.FromJson(reader);
			break;
		case "AuditLogTrimmingRetention":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AuditLogTrimmingRetention"] = reader.ReadInt32();
			break;
		case "CanUpgrade":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanUpgrade"] = reader.ReadBoolean();
			break;
		case "CompatibilityLevel":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CompatibilityLevel"] = reader.ReadInt32();
			break;
		case "CurrentChangeToken":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CurrentChangeToken"] = reader.Read<ChangeToken>();
			break;
		case "EventReceivers":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("EventReceivers", EventReceivers, reader);
			EventReceivers.FromJson(reader);
			break;
		case "ExternalSharingTipsEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ExternalSharingTipsEnabled"] = reader.ReadBoolean();
			break;
		case "Features":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Features", Features, reader);
			Features.FromJson(reader);
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "LockIssue":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LockIssue"] = reader.ReadString();
			break;
		case "MaxItemsPerThrottledOperation":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MaxItemsPerThrottledOperation"] = reader.ReadUInt32();
			break;
		case "NeedsB2BUpgrade":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["NeedsB2BUpgrade"] = reader.ReadBoolean();
			break;
		case "Owner":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Owner", Owner, reader);
			Owner.FromJson(reader);
			break;
		case "PrimaryUri":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PrimaryUri"] = reader.ReadString();
			break;
		case "ReadOnly":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ReadOnly"] = reader.ReadBoolean();
			break;
		case "RecycleBin":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("RecycleBin", RecycleBin, reader);
			RecycleBin.FromJson(reader);
			break;
		case "RequiredDesignerVersion":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RequiredDesignerVersion"] = reader.ReadString();
			break;
		case "RootWeb":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("RootWeb", RootWeb, reader);
			RootWeb.FromJson(reader);
			break;
		case "SandboxedCodeActivationCapability":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SandboxedCodeActivationCapability"] = reader.ReadEnum<SandboxedCodeActivationCapabilities>();
			break;
		case "SecondaryContact":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("SecondaryContact", SecondaryContact, reader);
			SecondaryContact.FromJson(reader);
			break;
		case "ServerRelativeUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ServerRelativeUrl"] = reader.ReadString();
			break;
		case "ShareByEmailEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ShareByEmailEnabled"] = reader.ReadBoolean();
			break;
		case "ShareByLinkEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ShareByLinkEnabled"] = reader.ReadBoolean();
			break;
		case "ShowUrlStructure":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ShowUrlStructure"] = reader.ReadBoolean();
			break;
		case "TrimAuditLog":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TrimAuditLog"] = reader.ReadBoolean();
			break;
		case "UIVersionConfigurationEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UIVersionConfigurationEnabled"] = reader.ReadBoolean();
			break;
		case "UpgradeInfo":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UpgradeInfo"] = reader.Read<UpgradeInfo>();
			break;
		case "UpgradeReminderDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UpgradeReminderDate"] = reader.ReadDateTime();
			break;
		case "UpgradeScheduled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UpgradeScheduled"] = reader.ReadBoolean();
			break;
		case "UpgradeScheduledDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UpgradeScheduledDate"] = reader.ReadDateTime();
			break;
		case "Upgrading":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Upgrading"] = reader.ReadBoolean();
			break;
		case "Url":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Url"] = reader.ReadString();
			break;
		case "Usage":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Usage"] = reader.Read<UsageInfo>();
			break;
		case "UserCustomActions":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("UserCustomActions", UserCustomActions, reader);
			UserCustomActions.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public void UpdateClientObjectModelUseRemoteAPIsPermissionSetting(bool requireUseRemoteAPIs)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UpdateClientObjectModelUseRemoteAPIsPermissionSetting", new object[1] { requireUseRemoteAPIs });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<bool> NeedsUpgradeByType(bool versionUpgrade, bool recursive)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "NeedsUpgradeByType", new object[2] { versionUpgrade, recursive });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public SiteHealthSummary RunHealthCheck(Guid ruleId, bool bRepair, bool bRunAlways)
	{
		ClientRuntimeContext context = base.Context;
		return new SiteHealthSummary(context, new ObjectPathMethod(context, base.Path, "RunHealthCheck", new object[3] { ruleId, bRepair, bRunAlways }));
	}

	[Remote]
	public void CreatePreviewSPSite(bool upgrade, bool sendemail)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "CreatePreviewSPSite", new object[2] { upgrade, sendemail });
		context.AddQuery(query);
	}

	[Remote]
	public void RunUpgradeSiteSession(bool versionUpgrade, bool queueOnly, bool sendEmail)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "RunUpgradeSiteSession", new object[3] { versionUpgrade, queueOnly, sendEmail });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<bool> DeleteMigrationJob(Guid id)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "DeleteMigrationJob", new object[1] { id });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public SPMigrationJobStatusCollection GetMigrationStatus()
	{
		ClientRuntimeContext context = base.Context;
		return new SPMigrationJobStatusCollection(context, new ObjectPathMethod(context, base.Path, "GetMigrationStatus", null));
	}

	[Remote]
	public ClientResult<MigrationJobState> GetMigrationJobStatus(Guid id)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetMigrationJobStatus", new object[1] { id });
		context.AddQuery(clientAction);
		ClientResult<MigrationJobState> clientResult = new ClientResult<MigrationJobState>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<Guid> CreateMigrationJob(Guid gWebId, string azureContainerSourceUri, string azureContainerManifestUri, string azureQueueReportUri)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "CreateMigrationJob", new object[4] { gWebId, azureContainerSourceUri, azureContainerManifestUri, azureQueueReportUri });
		context.AddQuery(clientAction);
		ClientResult<Guid> clientResult = new ClientResult<Guid>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<Guid> CreateMigrationIngestionJob(Guid gWebId, string azureContainerSourceUri, string azureContainerManifestUri, string azureQueueReportUri, IngestionTaskKey ingestionTaskKey)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "CreateMigrationIngestionJob", new object[5] { gWebId, azureContainerSourceUri, azureContainerManifestUri, azureQueueReportUri, ingestionTaskKey });
		context.AddQuery(clientAction);
		ClientResult<Guid> clientResult = new ClientResult<Guid>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ChangeCollection GetChanges(ChangeQuery query)
	{
		ClientRuntimeContext context = base.Context;
		return new ChangeCollection(context, new ObjectPathMethod(context, base.Path, "GetChanges", new object[1] { query }));
	}

	[Remote]
	public Web OpenWeb(string strUrl)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && strUrl == null)
		{
			throw ClientUtility.CreateArgumentNullException("strUrl");
		}
		Dictionary<string, Web> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("OpenWeb", out var value))
		{
			dictionary = (Dictionary<string, Web>)value;
		}
		else
		{
			dictionary = new Dictionary<string, Web>(StringComparer.OrdinalIgnoreCase);
			base.ObjectData.MethodReturnObjects["OpenWeb"] = dictionary;
		}
		Web value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(strUrl, out value2))
		{
			return value2;
		}
		value2 = new Web(context, new ObjectPathMethod(context, base.Path, "OpenWeb", new object[1] { strUrl }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[strUrl] = value2;
		}
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(value2.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, value2);
		context.AddQuery(objectIdentityQuery);
		return value2;
	}

	[Remote]
	public Web OpenWebById(Guid gWebId)
	{
		ClientRuntimeContext context = base.Context;
		return new Web(context, new ObjectPathMethod(context, base.Path, "OpenWebById", new object[1] { gWebId }));
	}

	[Remote]
	public WebTemplateCollection GetWebTemplates(uint LCID, int overrideCompatLevel)
	{
		ClientRuntimeContext context = base.Context;
		return new WebTemplateCollection(context, new ObjectPathMethod(context, base.Path, "GetWebTemplates", new object[2] { LCID, overrideCompatLevel }));
	}

	[Remote]
	public ListTemplateCollection GetCustomListTemplates(Web web)
	{
		ClientRuntimeContext context = base.Context;
		return new ListTemplateCollection(context, new ObjectPathMethod(context, base.Path, "GetCustomListTemplates", new object[1] { web }));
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
	public void ExtendUpgradeReminderDate()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "ExtendUpgradeReminderDate", null);
		context.AddQuery(query);
	}

	[Remote]
	public virtual void Invalidate()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Invalidate", null);
		context.AddQuery(query);
	}
}
