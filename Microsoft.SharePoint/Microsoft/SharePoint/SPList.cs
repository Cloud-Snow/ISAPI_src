using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Security.Permissions;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web;
using System.Web.Script.Serialization;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.Office.OpenWebApplication;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.ApplicationRuntime;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.DirectorySoap;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.JSGrid;
using Microsoft.SharePoint.JsonUtilities;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Meetings;
using Microsoft.SharePoint.PageInstrumentation;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Utilities.Syndication;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint;

/// <summary>Represents a list on a SharePoint Web site.</summary>
[ClientCallableType(Name = "List", ServerTypeId = "{D89F0B18-614E-4b4a-BAC0-FD6142B55448}", FactoryType = typeof(SPObjectFactory), ObjectUrlPathPropertyName = "Microsoft.SharePoint.SPObjectUrlPath.GetUrlPath", ObjectIdentityPropertyName = "CanonicalId", ObjectVersionPropertyName = "Version", EntityKeyPropertyNames = "ID", PatchUpdateMethodClientName = "Update", PutUpdateMethodClientName = "Update", DeleteMethodClientName = "DeleteObject", SampleUrl = "{apiroot}/web/lists({listid})", ETagPropertyName = "Version")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType(ForcePolymorphicForReturnTypes = true)]
public class SPList : SPSecurableObject
{
	internal enum ListUsageKind
	{
		ItemGet,
		ItemNew,
		ItemRemove,
		ItemSet,
		ItemsGet,
		ItemsMove
	}

	private const string ItemContentType = "Item";

	private const string ItemContentTypeId = "0x0";

	private const string k_strAlertTemplateName = "vti_AlertTemplateName";

	private const string k_strSmsAlertTemplateName = "vti_SmsAlertTemplateName";

	private const string k_strKnowledgePropertyName = "vti_Knowledge";

	internal const string k_strUseFormsForDisplayPropertyName = "vti_UseFormsForDisplay";

	private const string k_strHasUpdatedTitle = "vti_HasUpdatedTitle";

	private const int maxSendToNameLen = 255;

	private const int maxSendToUrlLen = 255;

	private const string ZeroRoundTripDisabledPropertyName = "DisableOpenFileAsync";

	private const string CheckoutUserIdFieldName = "CheckedOutUserId";

	private const string ViewFieldsStartTag = "<ViewFields>";

	private const string ViewFieldsEndTag = "</ViewFields>";

	private const string c_FilterOnly = "FilterOnly";

	private const string c_Filter = "Filter";

	internal const SPBasePermissions PermissionsToRemoveForReadOnlyUI = SPBasePermissions.AddListItems | SPBasePermissions.EditListItems | SPBasePermissions.DeleteListItems | SPBasePermissions.ApproveItems | SPBasePermissions.DeleteVersions | SPBasePermissions.CancelCheckout;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal SPListCollection m_Lists;

	internal bool m_bDataSourceInitialized;

	private SPListDataSource m_datasrc;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal object[,] m_arrListProps;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal uint m_iRow;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal ListDictionary m_ListAttributesDict;

	private string m_InternalName;

	private bool m_bOnQuickLaunchInited;

	private bool m_bOnQuickLaunch;

	private SPFieldCollection m_Fields;

	private SPFormCollection m_Forms;

	private SPFormCollection m_LightweightForms;

	private SPViewCollection m_Views;

	private SPViewCollection m_LightweightViews;

	private SPSecurableObjectImpl m_SecurableObjectImpl;

	private SPReusableAcl m_acl;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected SPPermissionCollection m_Permissions;

	private bool m_EmailAliasUpdated;

	private bool m_SilentlyIgnoreUnavailableEmailAliases;

	private bool m_ForceUpdateDms;

	private bool m_bMiscPropsDirty;

	private string m_strAlertTemplateName;

	private bool m_bAlertTemplateIdDirty;

	private string m_strSmsAlertTemplateName;

	private bool m_bSmsAlertTemplateIdDirty;

	private string m_OldEmailAlias;

	private SPListWorkflowAssociationCollection m_associatedWorkflowTemplates;

	private bool m_bSendToLocationSet;

	private string m_SendToLocationName;

	private string m_SendToLocationUrl;

	private SPAudit m_Audit;

	private bool m_FetchedListsPlusProps;

	private SPFieldIndexCollection m_fieldIndexes;

	private SPUserResourceCollection m_resources;

	private SPUserResource m_TitleResource;

	private SPUserResource m_DescriptionResource;

	private SPUserCustomActionCollection m_UserCustomActions;

	private bool m_bUnrestrictedUpdate;

	private bool m_bUnrestrictedUpdateInited;

	internal SPListItemCollection filteredItemsForHierarchy;

	internal SPQuery queryForHierarchy;

	private SPWeb m_parentWeb;

	internal string projectFieldsString;

	internal string joinsString;

	private bool m_bFullBlownView;

	private SPFolder m_rootFolder;

	private bool? m_isAttachmentLibrary;

	private bool m_bSelectorsDirty;

	private string m_entityTypeName;

	private Dictionary<string, object> m_listData;

	private SPContentTypeCollection m_ctcol;

	private SPEventReceiverDefinitionCollection m_eventReceivers;

	private bool m_bFetchedEffectivePermMask;

	private SPBasePermissions m_EffectivePermMask;

	private bool m_bFetchedInfoForCurrentFolder;

	private SPBasePermissions m_EffectivePermMaskForCurrentFolder;

	private int m_CurrentFolderId;

	private string m_strEditFormUrl;

	private string m_encodedListId;

	private static SPVolatileCache<string, byte[]> s_templateFileDcit = new SPVolatileCache<string, byte[]>();

	private static Hashtable s_templateTypeInfo;

	/// <summary>Gets the parent collection of lists to which the list belongs.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListCollection" /> object that represents the parent collection of lists.</returns>
	public SPListCollection Lists => m_Lists;

	/// <summary>Gets the parent Web site for the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the parent Web site.</returns>
	[ClientCallable]
	public SPWeb ParentWeb
	{
		get
		{
			if (Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(m_Lists.Web.ServerRelativeUrl, ParentWebUrl))
			{
				return m_Lists.Web;
			}
			if (m_parentWeb == null)
			{
				m_parentWeb = m_Lists.Web.Site.OpenWeb(ParentWebUrl);
			}
			return m_parentWeb;
		}
	}

	/// <summary>Gets the URL of the parent Web site for the list.</summary>
	/// <returns>A string that contains the URL.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.ServerRelativeUrl)]
	[ClientCallable]
	public string ParentWebUrl
	{
		get
		{
			EnsurePropsFresh();
			return (string)m_arrListProps[30u, m_iRow];
		}
	}

	/// <summary>Gets the collection of field objects that represents all the fields in the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the fields.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public SPFieldCollection Fields
	{
		get
		{
			if (m_Fields == null || m_Fields.IsDirty)
			{
				m_Fields = new SPFieldCollection(this);
			}
			return m_Fields;
		}
	}

	/// <summary>Gets the collection of view objects that represents all the views of the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPViewCollection" /> object that represents the views.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public SPViewCollection Views
	{
		get
		{
			if (m_Views == null || m_Views.IsDirty)
			{
				m_Views = new SPViewCollection(this);
			}
			return m_Views;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPUserCustomActionCollection" />.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public SPUserCustomActionCollection UserCustomActions
	{
		get
		{
			if (m_UserCustomActions == null)
			{
				SPUserCustomActionCollection userCustomActions = new SPUserCustomActionCollection(this);
				m_UserCustomActions = userCustomActions;
			}
			else
			{
				m_UserCustomActions.UnDirty(rebuildCollection: true);
			}
			return m_UserCustomActions;
		}
	}

	internal bool FullBlownView
	{
		get
		{
			return m_bFullBlownView;
		}
		set
		{
			m_bFullBlownView = value;
		}
	}

	internal SPViewCollection LightweightViews
	{
		get
		{
			if (m_Views != null && !m_Views.IsDirty)
			{
				return m_Views;
			}
			if (m_LightweightViews == null || m_LightweightViews.IsDirty)
			{
				m_LightweightViews = new SPViewCollection(this, m_bFullBlownView, needInitAllViews: false);
			}
			return m_LightweightViews;
		}
	}

	/// <summary>Gets a collection of form objects that represent the forms that are used in creating, editing, or displaying items in the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFormCollection" /> object that represents the forms.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public SPFormCollection Forms
	{
		get
		{
			if (m_Forms == null || m_Forms.IsDirty)
			{
				m_Forms = new SPFormCollection(this);
			}
			return m_Forms;
		}
	}

	internal SPFormCollection LightWeightForms
	{
		get
		{
			if (m_Forms != null && !m_Forms.IsDirty)
			{
				return m_Forms;
			}
			if (m_LightweightForms == null || m_LightweightForms.IsDirty)
			{
				m_LightweightForms = new SPFormCollection(this, bNeedInitAll: false);
			}
			return m_LightweightForms;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPListDataSource" />.</returns>
	[ClientCallableProperty(SetProperty = false, ExcludeFromDefaultRetrieve = true)]
	public SPListDataSource DataSource
	{
		get
		{
			if (!m_bDataSourceInitialized)
			{
				if (HasExternalDataSource)
				{
					m_datasrc = SPExternalList.GetListDataSource(this);
				}
				m_bDataSourceInitialized = true;
			}
			return m_datasrc;
		}
		internal set
		{
			m_datasrc = value;
			m_datasrc.ParentList = this;
			m_bDataSourceInitialized = true;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	[ClientCallableProperty(SetProperty = false)]
	public bool HasExternalDataSource
	{
		get
		{
			return (Flags & 0x400000000000L) != 0;
		}
		internal set
		{
			if (value)
			{
				Flags |= 70368744177664uL;
			}
			else
			{
				Flags &= 18446673704965373951uL;
			}
			m_ListAttributesDict["HasExternalDataSource"] = value;
		}
	}

	internal bool HasListScopedUserCustomActions
	{
		get
		{
			return 0 != (Flags & 0x1000000000000L);
		}
		set
		{
			if (value)
			{
				Flags |= 281474976710656uL;
			}
			else
			{
				Flags &= 18446462598732840959uL;
			}
			DirtyProps();
		}
	}

	public virtual bool UseFormsForDisplay
	{
		get
		{
			object obj = Properties["vti_UseFormsForDisplay"];
			if (obj == null)
			{
				return true;
			}
			if ((int)obj != 0)
			{
				return true;
			}
			return false;
		}
		set
		{
			Properties["vti_UseFormsForDisplay"] = (value ? 1 : 0);
		}
	}

	/// <summary>Gets the collection of all items in the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItemCollection" /> object that represents the collection of items.</returns>
	public SPListItemCollection Items
	{
		[ClientCallableExceptionConstraint(FixedId = "c", ErrorType = typeof(SPQueryThrottledException), Condition = "There is a throttle failure.", ErrorCode = -2147024860)]
		get
		{
			SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.Items.Get");
			LogByTemplate(ListUsageKind.ItemsGet);
			SPQuery sPQuery = new SPQuery();
			sPQuery.ViewAttributes = "Scope=\"Recursive\"";
			return GetItems(sPQuery);
		}
	}

	[ClientCallableProperty(Name = "Items", ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	internal SPListItemEntityCollection ItemEntitySet => new SPListItemEntityCollection(this);

	/// <summary>Gets the collection of folder items for the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItemCollection" /> collection that represents the folder items.</returns>
	public SPListItemCollection Folders
	{
		get
		{
			SPListItemCollection result = null;
			if (!HasExternalDataSource)
			{
				SPQuery sPQuery = new SPQuery();
				sPQuery.ViewAttributes = "Scope=\"RecursiveAll\"";
				sPQuery.Query = "<Where><Eq><FieldRef Name=\"FSObjType\" /><Value Type=\"Integer\">1</Value></Eq></Where>";
				result = GetItems(sPQuery);
			}
			return result;
		}
	}

	/// <summary>Use the <see cref="P:Microsoft.SharePoint.SPList.RoleAssignments" /> property instead, to get the collection of role assignments for the list. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the Permissions property returned the collection of permission objects that represented all the permissions for the list and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPPermissionCollection" /> object that represents the permissions.</returns>
	[Obsolete("Use the RoleAssignments property instead")]
	public SPPermissionCollection Permissions
	{
		get
		{
			if (m_Permissions == null)
			{
				m_Permissions = new SPPermissionCollection(ParentWeb, this);
			}
			return m_Permissions;
		}
	}

	/// <summary>Gets the collection of workflow association objects that represents all the workflows that are associated with the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWorkflowAssociationCollection" /> object that represents the workflows.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public SPWorkflowAssociationCollection WorkflowAssociations
	{
		get
		{
			if (m_associatedWorkflowTemplates == null)
			{
				m_associatedWorkflowTemplates = new SPListWorkflowAssociationCollection(this);
			}
			return m_associatedWorkflowTemplates;
		}
	}

	/// <summary>Gets the creation date and time for the list.</summary>
	/// <returns>A System.DateTime object that specifies when the list was created.</returns>
	[ClientCallable]
	public DateTime Created
	{
		get
		{
			EnsurePropsFresh();
			return DateTime.SpecifyKind((DateTime)m_arrListProps[11u, m_iRow], DateTimeKind.Utc);
		}
	}

	/// <summary>Gets the date and time that an item, field, or property of the list was last modified.</summary>
	/// <returns>A System.DateTime object that indicates the date and time.</returns>
	[ClientCallable]
	public DateTime LastItemModifiedDate
	{
		get
		{
			EnsurePropsFresh();
			return DateTime.SpecifyKind((DateTime)m_arrListProps[12u, m_iRow], DateTimeKind.Utc);
		}
		internal set
		{
			if (value.Year >= 1970 && value.Year <= 6000)
			{
				m_arrListProps[12u, m_iRow] = value;
				string value2 = value.ToString("yyyyMMdd HH:mm:ss", CultureInfo.InvariantCulture);
				m_ListAttributesDict["LastItemModifiedDate"] = value2;
			}
			else
			{
				ULS.SendTraceTag(2102617u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Invalid Date: {0}. The year must be between 1970 and 6000.", value);
			}
		}
	}

	/// <summary>Gets the date and time that an item in the list was last deleted.</summary>
	/// <returns>A System.DateTime object that indicates the date and time.</returns>
	[ClientCallable]
	public DateTime LastItemDeletedDate
	{
		get
		{
			EnsurePropsFresh();
			return DateTime.SpecifyKind((DateTime)m_arrListProps[13u, m_iRow], DateTimeKind.Utc);
		}
	}

	internal bool? HasRelatedLists
	{
		get
		{
			EnsurePropsFresh();
			return (bool?)m_arrListProps[39u, m_iRow];
		}
	}

	internal bool? HasRelatedCascadeLists
	{
		get
		{
			bool? hasRelatedLists = HasRelatedLists;
			if (hasRelatedLists == true && hasRelatedLists.HasValue && BaseTemplate != SPListTemplateType.Posts)
			{
				SPRelatedFieldCollection relatedFields = GetRelatedFields(SPRelationshipDeleteBehavior.Cascade);
				return relatedFields.Count > 0;
			}
			return null;
		}
	}

	internal string InternalName
	{
		get
		{
			if (m_InternalName == null)
			{
				m_InternalName = ID.ToString("B").ToUpper(CultureInfo.InvariantCulture);
			}
			return m_InternalName;
		}
	}

	/// <summary>Gets the GUID that identifies the list in the database.</summary>
	/// <returns>A GUID that identifies the list.</returns>
	[ClientCallable(Name = "Id")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)]
	public Guid ID => (Guid)m_arrListProps[3u, m_iRow];

	internal string CanonicalId => SPObjectFactory.GetListCanonicalId(this);

	internal PageImpressionManager PageImpressionManager { private get; set; }

	/// <summary>Gets or sets the description for the list.</summary>
	/// <returns>A string that contains the description.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string Description
	{
		get
		{
			if (CultureInfo.CurrentUICulture.LCID == Lists.Web.UICulture.LCID)
			{
				object obj = m_ListAttributesDict["Description"];
				if (obj != null)
				{
					return (string)obj;
				}
				EnsurePropsFresh();
				return (string)m_arrListProps[5u, m_iRow];
			}
			return DescriptionResource.Value;
		}
		set
		{
			if (!Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(Description, value))
			{
				DescriptionResource.Value = value;
			}
			if (CultureInfo.CurrentUICulture.LCID == Lists.Web.UICulture.LCID)
			{
				m_arrListProps[5u, m_iRow] = value;
				m_ListAttributesDict["Description"] = value;
			}
		}
	}

	/// <summary>Gets the folder that contains all the files that are used in working with the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFolder" /> object that represents the root folder.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public SPFolder RootFolder
	{
		get
		{
			if (m_rootFolder == null)
			{
				if (SPFarm.CheckFlag(ServerDebugFlags.DisableRootFolderId))
				{
					m_rootFolder = ParentWeb.GetFolder(RootFolderUrl);
				}
				else
				{
					m_rootFolder = new SPFolder(ParentWeb, RootFolderUrl, bServerRel: true, RootFolderUniqueId);
				}
			}
			return m_rootFolder;
		}
	}

	[ClientCallableProperty(SetProperty = false, ExcludeFromDefaultRetrieve = true)]
	public bool IsSiteAssetsLibrary
	{
		get
		{
			if (!m_isAttachmentLibrary.HasValue)
			{
				int? num = Properties["IsAttachmentLibrary"] as int?;
				if (num.HasValue)
				{
					m_isAttachmentLibrary = num > 0;
				}
				else
				{
					m_isAttachmentLibrary = false;
				}
			}
			return m_isAttachmentLibrary.Value;
		}
		set
		{
			m_isAttachmentLibrary = value;
			Properties["IsAttachmentLibrary"] = (value ? 1 : 0);
		}
	}

	/// <summary>Gets or sets the displayed title for the list.</summary>
	/// <returns>A string that contains the title.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 255)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string Title
	{
		get
		{
			if (CultureInfo.CurrentUICulture.LCID == Lists.Web.UICulture.LCID)
			{
				object obj = m_ListAttributesDict["NewListTitle"];
				if (obj != null)
				{
					return (string)obj;
				}
				EnsurePropsFresh();
				return (string)m_arrListProps[4u, m_iRow];
			}
			return TitleResource.Value;
		}
		set
		{
			if (!Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(Title, value))
			{
				TitleResource.Value = value;
			}
			if (CultureInfo.CurrentUICulture.LCID == Lists.Web.UICulture.LCID)
			{
				m_arrListProps[4u, m_iRow] = value;
				m_ListAttributesDict["NewListTitle"] = value;
			}
			HasUpdatedTitle = true;
		}
	}

	internal string PeekTitle
	{
		get
		{
			string result = null;
			if (m_arrListProps != null)
			{
				result = m_arrListProps[4u, m_iRow]?.ToString();
			}
			return result;
		}
	}

	internal string TitleOrFolderName
	{
		get
		{
			string rootFolderUrl = SPContext.Current.RootFolderUrl;
			if (rootFolderUrl == RootFolderUrl)
			{
				return Title;
			}
			string text = rootFolderUrl;
			int num = rootFolderUrl.IndexOf('?');
			if (num > 0)
			{
				text = text.Substring(0, num);
			}
			int num2 = text.LastIndexOf('/');
			if (num2 > 0)
			{
				text = text.Substring(num2 + 1);
			}
			return HttpUtility.UrlDecode(text);
		}
	}

	/// <summary>Gets or sets the direction of the reading order for the list.</summary>
	/// <returns>A string that contains ltr if the reading order is left-to-right, rtl if it is right-to-left, or none.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.Custom, FixedId = "a", Value = "It MUST be a case insensitive 'none' or 'rtl' or 'ltr'.")]
	[ClientCallable]
	public string Direction
	{
		get
		{
			string result = "none";
			object obj = m_ListAttributesDict["Direction"];
			int num;
			if (obj != null)
			{
				num = (int)obj;
			}
			else
			{
				EnsurePropsFresh();
				num = (int)m_arrListProps[15u, m_iRow];
			}
			switch (num)
			{
			case 0:
				result = "none";
				break;
			case 1:
				result = "ltr";
				break;
			case 2:
				result = "rtl";
				break;
			}
			return result;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			int num = 0;
			switch (value.ToLower())
			{
			case "none":
				num = 0;
				break;
			case "ltr":
				num = 1;
				break;
			case "rtl":
				num = 2;
				break;
			}
			m_arrListProps[15u, m_iRow] = num;
			m_ListAttributesDict["Direction"] = num;
		}
	}

	/// <summary>Gets a fragment in Collaborative Application Markup Language that specifies property values for the list.</summary>
	/// <returns>A string that contains a CAML fragment that specifies property values.</returns>
	public string PropertiesXml
	{
		get
		{
			using SPChunkedStringBuffer sPChunkedStringBuffer = new SPChunkedStringBuffer();
			using (SPXmlTextWriter sPXmlTextWriter = new SPXmlTextWriter(sPChunkedStringBuffer))
			{
				GetPropertiesXml(sPXmlTextWriter, bLocalizeUsingWebUICulture: true);
				sPXmlTextWriter.Flush();
			}
			return sPChunkedStringBuffer.ToString();
		}
	}

	/// <summary>Gets the schema in Collaborative Application Markup Language that defines the list.</summary>
	/// <returns>A string that contains the CAML schema.</returns>
	[ClientCallableConstraint(FixedId = "validstr", Type = ClientCallableConstraintType.Custom, Value = "It MUST be an XML document with root element's name \"List\" that conforms to ListDefinition type as defined in [MS-WSSCAML] section 2.3.2.6.")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public string SchemaXml
	{
		get
		{
			using SPChunkedStringBuffer sPChunkedStringBuffer = new SPChunkedStringBuffer();
			using (SPXmlTextWriter sPXmlTextWriter = new SPXmlTextWriter(sPChunkedStringBuffer))
			{
				GetSchemaXml(sPXmlTextWriter, bLocalizeUsingWebUICulture: true);
				sPXmlTextWriter.Flush();
			}
			return sPChunkedStringBuffer.ToString();
		}
	}

	public string SchemaXmlInCurrentUICulture
	{
		get
		{
			using SPChunkedStringBuffer sPChunkedStringBuffer = new SPChunkedStringBuffer();
			using (SPXmlTextWriter sPXmlTextWriter = new SPXmlTextWriter(sPChunkedStringBuffer))
			{
				GetSchemaXml(sPXmlTextWriter, bLocalizeUsingWebUICulture: false);
				sPXmlTextWriter.Flush();
			}
			return sPChunkedStringBuffer.ToString();
		}
	}

	/// <summary>Gets the base type for the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPBaseType" /> value that specifies the base type.</returns>
	[ClientCallableConstraint(FixedId = "a", Type = ClientCallableConstraintType.Custom, Value = "It MUST be one of the following values: GenericList, DocumentLibrary, DiscussionBoard, Survey, or Issue as specified in Microsoft.SharePoint.Client.BaseType (section x.x.x.x).")]
	[ClientCallable]
	public SPBaseType BaseType => (SPBaseType)m_arrListProps[8u, m_iRow];

	/// <summary>Gets the version number of the list.</summary>
	/// <returns>A 32-bit integer that specifies the version number.</returns>
	public int Version
	{
		get
		{
			EnsurePropsFresh();
			return (int)m_arrListProps[14u, m_iRow];
		}
	}

	/// <summary>Gets the server-relative URL for the icon that represents the list.</summary>
	/// <returns>A string that contains the URL.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.Custom, FixedId = "a", Value = "It MUST be a server-relative URL or an absolute URL.")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 255)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string ImageUrl
	{
		get
		{
			EnsurePropsFresh();
			return (string)m_arrListProps[6u, m_iRow];
		}
		set
		{
			Uri result = null;
			if (string.IsNullOrWhiteSpace(value) || value.Length > 255 || !Uri.TryCreate(value, UriKind.RelativeOrAbsolute, out result))
			{
				throw new NotSupportedException();
			}
			m_arrListProps[6u, m_iRow] = value;
			m_ListAttributesDict["Image"] = value;
		}
	}

	/// <summary>Gets the number of items in the list.</summary>
	/// <returns>A 32-bit integer that indicates the number of items.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.Custom, FixedId = "a", Value = "It MUST be a greater than or equal to zero.")]
	[ClientCallable]
	public int ItemCount
	{
		get
		{
			EnsurePropsFresh();
			return (int)m_arrListProps[20u, m_iRow];
		}
	}

	/// <summary>Gets or sets the maximum number of major versions allowed for an item in a document library that uses version control with major versions only.</summary>
	/// <returns>An integer value indicating the maximum number of versions.</returns>
	[ClientCallable]
	public int MajorVersionLimit
	{
		get
		{
			if (!EnableVersioning)
			{
				return 0;
			}
			object obj = m_ListAttributesDict["MajorVersionLimit"];
			if (obj != null)
			{
				return (int)obj;
			}
			EnsurePropsFresh();
			return (int)m_arrListProps[34u, m_iRow];
		}
		set
		{
			if (!EnableVersioning || value < 0 || value > 50000)
			{
				throw new NotSupportedException();
			}
			m_arrListProps[34u, m_iRow] = value;
			m_ListAttributesDict["MajorVersionLimit"] = value;
		}
	}

	/// <summary>Gets or sets the maximum number of major versions that are allowed for an item in a document library that uses version control with both major and minor versions.</summary>
	/// <returns>An integer value indicating the maximum number of versions.</returns>
	[ClientCallable]
	public int MajorWithMinorVersionsLimit
	{
		get
		{
			if (!EnableMinorVersions && !EnableModeration)
			{
				return 0;
			}
			object obj = m_ListAttributesDict["MajorWithMinorVersionsLimit"];
			if (obj != null)
			{
				return (int)obj;
			}
			EnsurePropsFresh();
			return (int)m_arrListProps[35u, m_iRow];
		}
		set
		{
			if ((!EnableMinorVersions && !EnableModeration) || value < 0 || value > 50000)
			{
				throw new NotSupportedException();
			}
			m_arrListProps[35u, m_iRow] = value;
			m_ListAttributesDict["MajorWithMinorVersionsLimit"] = value;
		}
	}

	/// <summary>Gets an <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents information about the user who created the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents information about the user.</returns>
	public SPUser Author
	{
		get
		{
			EnsurePropsFresh();
			int id = (int)m_arrListProps[25u, m_iRow];
			return ParentWeb.SiteUsers.GetByID(id);
		}
	}

	/// <summary>Gets or sets the strong name of a file in the global assembly cache that provides a Windows SharePoint Services 2.0 event handler for document library events.</summary>
	/// <returns>A string that contains the name of the assembly file. This property setting does not affect Windows SharePoint Services 3.0 events. </returns>
	[Obsolete("Use V3 style events")]
	public string EventSinkAssembly
	{
		get
		{
			object obj = m_ListAttributesDict["EventSinkAssembly"];
			if (obj != null)
			{
				return (string)obj;
			}
			EnsurePropsFresh();
			return (string)m_arrListProps[26u, m_iRow];
		}
		set
		{
			if (SPBaseType.DocumentLibrary != BaseType)
			{
				throw new NotSupportedException();
			}
			CheckPermissions(SPBasePermissions.ManagePermissions);
			if (value == null)
			{
				value = string.Empty;
			}
			m_arrListProps[26u, m_iRow] = value;
			m_ListAttributesDict["EventSinkAssembly"] = value;
		}
	}

	/// <summary>Gets or sets the fully qualified, case-sensitive name of a class that defines a Windows SharePoint Services 2.0 event handler for document library events.</summary>
	/// <returns>A string that contains the name of the class. This property setting does not affect Windows SharePoint Services 3.0 events. </returns>
	[Obsolete("Use V3 style events")]
	public string EventSinkClass
	{
		get
		{
			object obj = m_ListAttributesDict["EventSinkClass"];
			if (obj != null)
			{
				return (string)obj;
			}
			EnsurePropsFresh();
			return (string)m_arrListProps[27u, m_iRow];
		}
		set
		{
			if (SPBaseType.DocumentLibrary != BaseType)
			{
				throw new NotSupportedException();
			}
			CheckPermissions(SPBasePermissions.ManagePermissions);
			if (value == null)
			{
				value = string.Empty;
			}
			m_arrListProps[27u, m_iRow] = value;
			m_ListAttributesDict["EventSinkClass"] = value;
		}
	}

	/// <summary>Gets or sets an arbitrary string for use by a Windows SharePoint Services 2.0 event handler for document library events.</summary>
	/// <returns>A string for use by an event handler. This property setting does not affect Windows SharePoint Services 3.0 events. </returns>
	[Obsolete("Use V3 style events")]
	public string EventSinkData
	{
		get
		{
			object obj = m_ListAttributesDict["EventSinkData"];
			if (obj != null)
			{
				return (string)obj;
			}
			EnsurePropsFresh();
			return (string)m_arrListProps[28u, m_iRow];
		}
		set
		{
			if (SPBaseType.DocumentLibrary != BaseType)
			{
				throw new NotSupportedException();
			}
			CheckPermissions(SPBasePermissions.ManagePermissions);
			if (value == null)
			{
				value = string.Empty;
			}
			m_arrListProps[28u, m_iRow] = value;
			m_ListAttributesDict["EventSinkData"] = value;
		}
	}

	/// <summary>Gets or sets the base permissions for anonymous users of the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that specifies the permissions given to anonymous users of the list. An anonymous user cannot edit, add, or delete documents in a library, even though AddListItems and EditListItems values can be specified through this property.</returns>
	public SPBasePermissions AnonymousPermMask64
	{
		get
		{
			EnsurePropsFresh();
			return (SPBasePermissions)(long)m_arrListProps[21u, m_iRow];
		}
		set
		{
			if (!HasUniqueRoleAssignments)
			{
				throw new SPException(SPResource.GetString("InheritedWeb"));
			}
			if (value != AnonymousPermMask64)
			{
				if ((value & SPBasePermissions.AnonymousSearchAccessList) != 0 && !ParentWeb.DoesUserHavePermissions(SPBasePermissions.ManagePermissions))
				{
					SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException(SPResource.GetString("AnonAccessManagePermissionsRequired")));
				}
				SPSecurity.SetListInHttpContext(HttpContext.Current, InternalName);
				SPWeb parentWeb = ParentWeb;
				parentWeb.Request.SetAnonymousAccessMask(parentWeb.Url, InternalName, (ulong)value);
				m_arrListProps[21u, m_iRow] = value;
			}
		}
	}

	/// <summary>Obsolete. Use the <see cref="P:Microsoft.SharePoint.SPList.AnonymousPermMask64" /> property to get or set the base permissions for anonymous users of the list instead. (In Windows SharePoint Services 2.0, the AnonymousPermMask property got or set the permissions for anonymous users of the list.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRights" /> value that specifies permissions for the list.</returns>
	[Obsolete("Use the AnonymousPermMask64 property instead")]
	public SPRights AnonymousPermMask
	{
		get
		{
			return (SPRights)AnonymousPermMask64;
		}
		set
		{
			AnonymousPermMask64 = (SPBasePermissions)value;
		}
	}

	[ClientCallable(Name = "BaseTemplate")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxValue, Value = int.MaxValue)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MinValue, Value = 0)]
	internal int BaseTemplate_Client => (int)BaseTemplate;

	/// <summary>Gets the list definition type on which the list is based.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListTemplateType" /> value that identifies the list definition type.</returns>
	public SPListTemplateType BaseTemplate
	{
		get
		{
			EnsurePropsFresh();
			return (SPListTemplateType)m_arrListProps[10u, m_iRow];
		}
	}

	/// <summary>Use the <see cref="P:Microsoft.SharePoint.SPList.DefaultContentApprovalWorkflowId" /> property instead.</summary>
	[Obsolete("Use the DefaultContentApprovalWorkflowId property instead")]
	public Guid DefaultApprovalWorkflowId
	{
		get
		{
			return DefaultContentApprovalWorkflowId;
		}
		set
		{
			DefaultContentApprovalWorkflowId = value;
		}
	}

	/// <summary>Gets or sets the globally unique identifier (GUID) of a workflow association that is used to manage the Content Approval process for the list.</summary>
	/// <returns>A System.Guid object that identifies a workflow association that has already been added to the list.</returns>
	[ClientCallable]
	public Guid DefaultContentApprovalWorkflowId
	{
		get
		{
			Guid guid = Guid.Empty;
			if (EnableMinorVersions && EnableModeration)
			{
				EnsurePropsFresh();
				object obj = m_arrListProps[36u, m_iRow];
				if (obj != null)
				{
					Type type = obj.GetType();
					if (type == typeof(Guid))
					{
						guid = (Guid)obj;
					}
					else if (type == typeof(byte[]))
					{
						guid = new Guid((byte[])obj);
					}
					else if (type == typeof(string))
					{
						guid = new Guid((string)obj);
					}
					SPWorkflowAssociation sPWorkflowAssociation = WorkflowAssociations[guid];
					if (sPWorkflowAssociation == null || sPWorkflowAssociation.Id == Guid.Empty)
					{
						guid = Guid.Empty;
					}
				}
			}
			return guid;
		}
		set
		{
			if (!(DefaultContentApprovalWorkflowId == value))
			{
				if (!EnableMinorVersions || !EnableModeration)
				{
					throw new SPException(SPResource.GetString("AddListWorkflowListSetting"));
				}
				SPWorkflowAssociation sPWorkflowAssociation = WorkflowAssociations[value];
				if (value != Guid.Empty && (sPWorkflowAssociation == null || sPWorkflowAssociation.Id != value))
				{
					throw new SPException(SPResource.GetString("AddListWorkflowNotExisting"));
				}
				m_arrListProps[36u, m_iRow] = value;
				m_ListAttributesDict["DefaultWorkflowId"] = value;
			}
		}
	}

	/// <summary>Gets the globally unique identifier (GUID) of a template feature that is associated with the list.</summary>
	/// <returns>The GUID of the template feature.</returns>
	[ClientCallable]
	public Guid TemplateFeatureId
	{
		get
		{
			Guid result = Guid.Empty;
			uint num = 9u;
			EnsurePropsFresh();
			object obj = m_arrListProps[num, m_iRow];
			if (obj != null)
			{
				Type type = obj.GetType();
				if (type == typeof(Guid))
				{
					result = (Guid)obj;
				}
				else if (type == typeof(byte[]))
				{
					result = new Guid((byte[])obj);
				}
				else if (type == typeof(string))
				{
					string text = (string)obj;
					if (!string.IsNullOrEmpty(text))
					{
						result = new Guid(text);
					}
				}
			}
			return result;
		}
	}

	/// <summary>Gets the URL of the default view for the list.</summary>
	/// <returns>A string that contains the URL.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.ServerRelativeUrl)]
	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public string DefaultViewUrl
	{
		get
		{
			EnsurePropsFresh();
			string text = (string)m_arrListProps[1u, m_iRow];
			if (text != null)
			{
				return text;
			}
			if (DefaultView != null)
			{
				return DefaultView.ServerRelativeUrl;
			}
			return RootFolderUrl;
		}
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.Custom, FixedId = "a", Value = "Client MUST set a server-relative URL and the server MUST return a site-relative URL.")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public string DefaultEditFormUrl
	{
		get
		{
			return GetServerRelativeDefaultFormUrl(PAGETYPE.PAGE_EDITFORM, useMobileForm: false);
		}
		set
		{
			SetServerRelativeDefaultFormUrl(PAGETYPE.PAGE_EDITFORM, value);
		}
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.Custom, FixedId = "a", Value = "Client MUST set a server-relative URL and the server MUST return a site-relative URL.")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public string DefaultNewFormUrl
	{
		get
		{
			return GetServerRelativeDefaultFormUrl(PAGETYPE.PAGE_NEWFORM, useMobileForm: false);
		}
		set
		{
			SetServerRelativeDefaultFormUrl(PAGETYPE.PAGE_NEWFORM, value);
		}
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.Custom, FixedId = "a", Value = "Client MUST set a server-relative URL and the server MUST return a site-relative URL.")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public string DefaultDisplayFormUrl
	{
		get
		{
			return GetServerRelativeDefaultFormUrl(PAGETYPE.PAGE_DISPLAYFORM, useMobileForm: false);
		}
		set
		{
			SetServerRelativeDefaultFormUrl(PAGETYPE.PAGE_DISPLAYFORM, value);
		}
	}

	public string MobileDefaultEditFormUrl => GetServerRelativeDefaultFormUrl(PAGETYPE.PAGE_EDITFORM, useMobileForm: true);

	public string MobileDefaultNewFormUrl => GetServerRelativeDefaultFormUrl(PAGETYPE.PAGE_NEWFORM, useMobileForm: true);

	public string MobileDefaultDisplayFormUrl => GetServerRelativeDefaultFormUrl(PAGETYPE.PAGE_DISPLAYFORM, useMobileForm: true);

	/// <summary>Gets the URL of the default mobile view for the list.</summary>
	/// <returns>A string that contains the URL.</returns>
	public string MobileDefaultViewUrl
	{
		get
		{
			EnsurePropsFresh();
			string text = (string)m_arrListProps[2u, m_iRow];
			if (text != null)
			{
				return text;
			}
			return "";
		}
	}

	internal bool SilentlyIgnoreUnavailableEmailAliases
	{
		get
		{
			return m_SilentlyIgnoreUnavailableEmailAliases;
		}
		set
		{
			m_SilentlyIgnoreUnavailableEmailAliases = value;
		}
	}

	/// <summary>If e-mail notification is enabled, gets or sets the e-mail address to use to notify to the owner of an item when an assignment has changed or the item has been updated.</summary>
	/// <returns>A string that contains the e-mail address.</returns>
	public string EmailAlias
	{
		get
		{
			object obj = m_ListAttributesDict["EmailAlias"];
			string text;
			if (obj != null)
			{
				text = (string)obj;
			}
			else
			{
				EnsurePropsFresh();
				text = (string)m_arrListProps[29u, m_iRow];
			}
			if (text != null && text.Length == 0)
			{
				return null;
			}
			return text;
		}
		set
		{
			if (SPMeeting.IsMeetingWorkspaceWeb(ParentWeb))
			{
				throw new SPException(SPResource.GetString("EmailAliasNotAllowed"));
			}
			CheckPermissions(SPBasePermissions.ManageLists);
			if (value == null)
			{
				value = string.Empty;
			}
			if (!string.IsNullOrEmpty(value))
			{
				SPEmailMap.ValidateAlias(value);
			}
			if (!m_EmailAliasUpdated)
			{
				m_EmailAliasUpdated = true;
				m_OldEmailAlias = EmailAlias;
			}
			m_arrListProps[29u, m_iRow] = value;
			m_ListAttributesDict["EmailAlias"] = value;
		}
	}

	/// <summary>Gets a Boolean value specifying whether the list can receive e-mail.</summary>
	/// <returns>true if the list can receive e-mail; otherwise, false.</returns>
	public bool CanReceiveEmail
	{
		get
		{
			if (SPEmailHandler.HasHandler(BaseTemplate) || HasExternalEmailHandler)
			{
				return !SPMeeting.IsMeetingWorkspaceWeb(ParentWeb);
			}
			return false;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPUserResource" />.</returns>
	[ClientCallable]
	public SPUserResource TitleResource
	{
		get
		{
			if (m_TitleResource == null)
			{
				EnsurePropsFresh();
				string value = (string)m_arrListProps[4u, m_iRow];
				string text = m_arrListProps[43u, m_iRow] as string;
				if (text == null)
				{
					EnsureListsPlusPropertiesFresh();
					text = (string)m_arrListProps[43u, m_iRow];
				}
				bool isDataFetched = false;
				if (CultureInfo.CurrentUICulture.LCID != Lists.Web.UICulture.LCID && (string.IsNullOrEmpty(text) || !text.StartsWith("$Resources", StringComparison.Ordinal)))
				{
					m_TitleResource = UserResources["_ListTitle"];
					isDataFetched = true;
				}
				if (m_TitleResource == null)
				{
					m_TitleResource = new SPUserResource("_ListTitle", value, SPResourceType.SingleLine, this, text, Lists.Web.UICulture, isDataFetched);
				}
				m_TitleResource.Class = SPResourceCategory.ListTitle;
			}
			return m_TitleResource;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPUserResource" />.</returns>
	[ClientCallable]
	public SPUserResource DescriptionResource
	{
		get
		{
			if (m_DescriptionResource == null)
			{
				EnsurePropsFresh();
				string value = (string)m_arrListProps[5u, m_iRow];
				string text = m_arrListProps[44u, m_iRow] as string;
				if (text == null)
				{
					EnsureListsPlusPropertiesFresh();
					text = (string)m_arrListProps[44u, m_iRow];
				}
				bool isDataFetched = false;
				if (CultureInfo.CurrentUICulture.LCID != Lists.Web.UICulture.LCID && (string.IsNullOrEmpty(text) || !text.StartsWith("$Resources", StringComparison.Ordinal)))
				{
					m_DescriptionResource = UserResources["_ListDescription"];
					isDataFetched = true;
				}
				if (m_DescriptionResource == null)
				{
					m_DescriptionResource = new SPUserResource("_ListDescription", value, SPResourceType.MultiLine, this, text, Lists.Web.UICulture, isDataFetched);
				}
				m_DescriptionResource.Class = SPResourceCategory.ListDescription;
			}
			return m_DescriptionResource;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPUserResourceCollection" />.</returns>
	public SPUserResourceCollection UserResources
	{
		get
		{
			if (m_resources == null)
			{
				m_resources = new SPUserResourceCollection(this);
			}
			return m_resources;
		}
	}

	internal bool HasExternalEmailHandler
	{
		get
		{
			bool result = false;
			foreach (SPEventReceiverDefinition eventReceiver in EventReceivers)
			{
				if (eventReceiver.Type == SPEventReceiverType.EmailReceived)
				{
					result = true;
				}
			}
			return result;
		}
	}

	/// <summary>Gets the default view for the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPView" /> object that represents the default view.</returns>
	[ClientCallable]
	public SPView DefaultView => Views.DefaultView;

	public SPView MobileDefaultView => Views.MobileDefaultView;

	internal ulong Flags
	{
		get
		{
			EnsurePropsFresh();
			return Convert.ToUInt64(m_arrListProps[19u, m_iRow], CultureInfo.InvariantCulture);
		}
		set
		{
			m_arrListProps[19u, m_iRow] = value;
		}
	}

	internal uint Flags32 => (uint)(Flags & 0xFFFFFFFFu);

	private ulong Flags2
	{
		get
		{
			EnsurePropsFresh();
			return Convert.ToUInt64(m_arrListProps[46u, m_iRow], CultureInfo.InvariantCulture);
		}
		set
		{
			if (!ParentWeb.Site.ContentDatabase.SupportsAllListsFlags2)
			{
				if (value != 0)
				{
					throw new NotSupportedException();
				}
			}
			else
			{
				m_arrListProps[46u, m_iRow] = value;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value specifying whether the list can be deleted.</summary>
	/// <returns>true if the list can be deleted; otherwise, false.</returns>
	public bool AllowDeletion
	{
		get
		{
			return (Flags & 4) == 0;
		}
		set
		{
			if (value)
			{
				Flags &= 4294967291uL;
			}
			else
			{
				Flags |= 4uL;
			}
			m_ListAttributesDict["AllowDeletion"] = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the list can be deployed with a dependent list.</summary>
	/// <returns>true if the list can be deployed with a dependent list; otherwise, false.</returns>
	public bool EnableDeployWithDependentList
	{
		get
		{
			object obj = m_ListAttributesDict["DisableDeployWithDependentList"];
			if (obj != null)
			{
				return !(bool)obj;
			}
			return (Flags & 0x8000000) == 0;
		}
		set
		{
			if (value)
			{
				Flags &= 18446744073575333887uL;
			}
			else
			{
				Flags |= 134217728uL;
			}
			m_ListAttributesDict["DisableDeployWithDependentList"] = !value;
		}
	}

	/// <summary>Gets or sets a Boolean value specifying whether the list can be deployed.</summary>
	/// <returns>true if the list can be deployed; otherwise, false.</returns>
	[Obsolete("EnableDeployList has been deprecated")]
	public bool EnableDeployingList
	{
		get
		{
			return true;
		}
		set
		{
		}
	}

	/// <summary>Gets or sets a Boolean value specifying whether users are allowed to give multiple responses to the survey.</summary>
	/// <returns>true if users are allowed to give multiple responses to the survey; otherwise, false.</returns>
	public bool AllowMultiResponses
	{
		get
		{
			object obj = m_ListAttributesDict["AllowMultiVote"];
			if (obj != null)
			{
				return (string)obj == "on";
			}
			return (Flags & 0x800) != 0;
		}
		set
		{
			if (value)
			{
				if (BaseType != SPBaseType.Survey)
				{
					throw new SPException(SPResource.GetString("MultipleResponsesNotAllowed"));
				}
				Flags |= 2048uL;
				m_ListAttributesDict["AllowMultiVote"] = "on";
			}
			else
			{
				Flags &= 18446744073709549567uL;
				m_ListAttributesDict["AllowMultiVote"] = "off";
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether attachments can be added to items in the list.</summary>
	/// <returns>true if attachments can be added to list items; otherwise, false.</returns>
	[ClientCallable]
	public bool EnableAttachments
	{
		get
		{
			if (BaseType == SPBaseType.DocumentLibrary || BaseType == SPBaseType.Survey)
			{
				return false;
			}
			if (BaseTemplate == SPListTemplateType.Comments || BaseTemplate == SPListTemplateType.Categories)
			{
				return false;
			}
			if (HasExternalDataSource)
			{
				return false;
			}
			object obj = m_ListAttributesDict["DisableAttachments"];
			if (obj != null)
			{
				return (int)obj == 1;
			}
			return (Flags & 8) == 0;
		}
		set
		{
			if (value)
			{
				if (BaseType == SPBaseType.DocumentLibrary || BaseType == SPBaseType.Survey || HasExternalDataSource)
				{
					throw new SPException(SPResource.GetString("AttachmentsNotAllowed"));
				}
				Flags &= 18446744073709551607uL;
				m_ListAttributesDict["DisableAttachments"] = 1;
			}
			else
			{
				Flags |= 8uL;
				m_ListAttributesDict["DisableAttachments"] = 2;
			}
		}
	}

	/// <summary>Gets a Boolean value that specifies whether server template folder creation is enabled for the list.</summary>
	/// <returns>true if folder creation is enabled; otherwise, false.</returns>
	[ClientCallable]
	public bool ServerTemplateCanCreateFolders
	{
		get
		{
			if (BaseTemplate == SPListTemplateType.WebTemplateCatalog || BaseTemplate == SPListTemplateType.WebPartCatalog || BaseTemplate == SPListTemplateType.ListTemplateCatalog || BaseTemplate == SPListTemplateType.SolutionCatalog || BaseTemplate == SPListTemplateType.ThemeCatalog || BaseTemplate == SPListTemplateType.UserInformation || BaseTemplate == SPListTemplateType.Survey || (SPMeeting.IsMeetingWorkspaceWeb(ParentWeb) && BaseType != SPBaseType.DocumentLibrary) || HasExternalDataSource)
			{
				return false;
			}
			SPListTemplateCollection listTemplates = ParentWeb.ListTemplates;
			bool result = true;
			foreach (SPListTemplate item in listTemplates)
			{
				if (item.Type == BaseTemplate)
				{
					result = item.AllowsFolderCreation;
					break;
				}
			}
			return result;
		}
	}

	internal SPListTemplate ServerTemplate => ParentWeb.ListTemplates.FindServerTemplate(TemplateFeatureId, (int)BaseTemplate);

	/// <summary>Gets or sets a Boolean value that specifies whether folders can be created for the list.</summary>
	/// <returns>true if folders can be created for the list; otherwise, false.</returns>
	[ClientCallable]
	public bool EnableFolderCreation
	{
		get
		{
			object obj = m_ListAttributesDict["DisableFolders"];
			if (obj != null)
			{
				return !(bool)obj;
			}
			return (Flags & 0x20000000) == 0;
		}
		set
		{
			bool enableFolderCreation = EnableFolderCreation;
			if (value)
			{
				if (!ServerTemplateCanCreateFolders)
				{
					throw new SPException(SPResource.GetString("FoldersNotAllowed"));
				}
				Flags &= 18446744073172680703uL;
				m_ListAttributesDict["DisableFolders"] = false;
			}
			else
			{
				Flags |= 536870912uL;
				m_ListAttributesDict["DisableFolders"] = true;
			}
			if (value != enableFolderCreation)
			{
				if (value)
				{
					SQM.DpIncrementOne(SQMDP.DATAID_LISTFOLDERSENABLED);
				}
				else
				{
					SQM.DpIncrementOne(SQMDP.DATAID_LISTFOLDERSDISABLED);
				}
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether Content Approval is enabled for the list.</summary>
	/// <returns>true if Content Approval is enabled; otherwise, false.</returns>
	[ClientCallable]
	public bool EnableModeration
	{
		get
		{
			object obj = m_ListAttributesDict["Moderated"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return (Flags & 0x400) != 0;
		}
		[ClientCallableExceptionConstraint(FixedId = "b", Condition = "External list does not support setting the EnableModeration property to true.", ErrorType = typeof(NotSupportedException))]
		set
		{
			if (value)
			{
				if (HasExternalDataSource)
				{
					SPExternalList.ThrowNotSupportedValueForSetter("EnableModeration", value, GetType());
				}
				Flags |= 1024uL;
			}
			else
			{
				Flags &= 18446744073709550591uL;
			}
			m_ListAttributesDict["Moderated"] = value;
		}
	}

	public bool ForceDefaultContentType
	{
		get
		{
			object obj = m_ListAttributesDict["ForceDefaultContentType"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return (Flags & 0x100000000L) != 0;
		}
		set
		{
			if (value)
			{
				Flags |= 4294967296uL;
			}
			else
			{
				Flags &= 18446744069414584319uL;
			}
			m_ListAttributesDict["ForceDefaultContentType"] = value;
		}
	}

	public bool FetchPropertyBagForListView
	{
		get
		{
			object obj = m_ListAttributesDict["FetchPropertyBagForListView"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return (Flags & 0x40000000000L) != 0;
		}
		set
		{
			if (value)
			{
				Flags |= 4398046511104uL;
			}
			else
			{
				Flags &= 18446739675663040511uL;
			}
			m_ListAttributesDict["FetchPropertyBagForListView"] = value;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool IsThrottled
	{
		get
		{
			if (EnableThrottling)
			{
				return ItemCount > ParentWeb.Site.WebApplication.MaxItemsPerThrottledOperation;
			}
			return false;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether versioning is enabled for the document library.</summary>
	/// <returns>true if versioning is enabled; otherwise, false.</returns>
	[ClientCallable]
	public bool EnableVersioning
	{
		get
		{
			object obj = m_ListAttributesDict["VersioningEnabled"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return (Flags & 0x80) != 0;
		}
		[ClientCallableExceptionConstraint(FixedId = "b", Condition = "External list does not support setting the EnableVersioning property to true.", ErrorType = typeof(NotSupportedException))]
		set
		{
			if (BaseType == SPBaseType.Survey)
			{
				throw new ArgumentException();
			}
			if (value)
			{
				if (HasExternalDataSource)
				{
					SPExternalList.ThrowNotSupportedValueForSetter("EnableVersioning", value, GetType());
				}
				Flags |= 128uL;
			}
			else
			{
				Flags &= 18446744073709551487uL;
				Flags &= 18446744073709027327uL;
				m_ListAttributesDict["EnableMinorVersions"] = value;
			}
			m_ListAttributesDict["VersioningEnabled"] = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether forced checkout is enabled for the document library.</summary>
	/// <returns>true if forced checkout is enabled; otherwise, false.</returns>
	[ClientCallable]
	public bool ForceCheckout
	{
		get
		{
			if (BaseType != SPBaseType.DocumentLibrary)
			{
				return false;
			}
			object obj = m_ListAttributesDict["ForceCheckout"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return (Flags & 0x40000) != 0;
		}
		set
		{
			if (value)
			{
				if (HasExternalDataSource)
				{
					SPExternalList.ThrowNotSupportedValueForSetter("ForceCheckout", value, GetType());
				}
				if (BaseType != SPBaseType.DocumentLibrary)
				{
					throw new SPException(SPResource.GetString("ForceCheckoutNotAllowed"));
				}
				Flags |= 262144uL;
			}
			else
			{
				Flags &= 18446744073709289471uL;
			}
			m_ListAttributesDict["ForceCheckout"] = value;
		}
	}

	internal bool WorkflowsAssociated
	{
		get
		{
			object obj = m_ListAttributesDict["WorkflowsAssociated"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return (Flags & 0x4000000) != 0;
		}
	}

	internal bool HasUniqueScopes
	{
		get
		{
			EnsurePropsFresh();
			return (bool)m_arrListProps[37u, m_iRow];
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool EnableThrottling
	{
		get
		{
			EnsurePropsFresh();
			bool flag = (bool)m_arrListProps[38u, m_iRow];
			return !flag;
		}
		set
		{
			bool listNoThrottle = !value;
			SetListNoThrottle(listNoThrottle);
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether minor versions are enabled when versioning is enabled for the document library. </summary>
	/// <returns>true if minor versions are enabled; otherwise, false.</returns>
	[ClientCallable]
	public bool EnableMinorVersions
	{
		get
		{
			if (BaseType != SPBaseType.DocumentLibrary)
			{
				return false;
			}
			object obj = m_ListAttributesDict["EnableMinorVersions"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return (Flags & 0x80000) != 0;
		}
		set
		{
			if (value)
			{
				if (BaseType != SPBaseType.DocumentLibrary)
				{
					throw new SPException(SPResource.GetString("MinorVersionNotAllowed"));
				}
				Flags |= 524288uL;
				Flags |= 128uL;
				m_ListAttributesDict["VersioningEnabled"] = value;
			}
			else
			{
				Flags &= 18446744073709027327uL;
			}
			m_ListAttributesDict["EnableMinorVersions"] = value;
		}
	}

	/// <summary>Gets or sets a value that determines the type of user who can view minor versions of document drafts within the list.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.DraftVisibilityType" /> value that specifies the type of user who can view minor versions.</returns>
	[ClientCallable]
	public DraftVisibilityType DraftVersionVisibility
	{
		get
		{
			if (EnableMinorVersions || EnableModeration)
			{
				if ((Flags & 0x100000) != 0)
				{
					return DraftVisibilityType.Author;
				}
				if ((Flags & 0x200000) != 0)
				{
					return DraftVisibilityType.Approver;
				}
			}
			return DraftVisibilityType.Reader;
		}
		set
		{
			switch (value)
			{
			case DraftVisibilityType.Reader:
				Flags &= 18446744073708503039uL;
				Flags &= 18446744073707454463uL;
				break;
			case DraftVisibilityType.Author:
				Flags |= 1048576uL;
				Flags &= 18446744073707454463uL;
				break;
			case DraftVisibilityType.Approver:
				Flags &= 18446744073708503039uL;
				Flags |= 2097152uL;
				break;
			default:
				throw new ArgumentException();
			}
			m_ListAttributesDict["DraftVersionVisibility"] = (int)value;
		}
	}

	/// <summary>Gets or sets a value that specifies whether to open list items in a client application or in the browser.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.DefaultItemOpen" /> value that specifies how to open items in the list.</returns>
	public DefaultItemOpen DefaultItemOpen
	{
		get
		{
			if (IrmEnabled && (Microsoft.SharePoint.Utilities.SPUtility.ContextCompatibilityLevel < 15 || SPWOPIHost.IsWacDisabledDueToIrm(this)))
			{
				return DefaultItemOpen.PreferClient;
			}
			if ((Flags & 0x8000000000000L) != 0)
			{
				if ((Flags & 0x10000000) != 0)
				{
					return DefaultItemOpen.Browser;
				}
				return DefaultItemOpen.PreferClient;
			}
			if (!ParentWeb.Site.BrowserDocumentsEnabled)
			{
				return DefaultItemOpen.PreferClient;
			}
			return DefaultItemOpen.Browser;
		}
		set
		{
			switch (value)
			{
			case DefaultItemOpen.PreferClient:
				Flags &= 18446744073441116159uL;
				break;
			case DefaultItemOpen.Browser:
				Flags |= 268435456uL;
				break;
			default:
				throw new ArgumentException();
			}
			Flags |= 2251799813685248uL;
			m_ListAttributesDict["DefaultItemOpen"] = (int)value;
			m_ListAttributesDict["DefaultItemOpenUseListSetting"] = true;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool DefaultItemOpenUseListSetting
	{
		get
		{
			return (Flags & 0x8000000000000L) != 0;
		}
		set
		{
			if (value)
			{
				Flags |= 2251799813685248uL;
				m_ListAttributesDict["DefaultItemOpenUseListSetting"] = true;
			}
			else
			{
				Flags &= 18444492273895866367uL;
				m_ListAttributesDict["DefaultItemOpenUseListSetting"] = false;
			}
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the content of the list is included when the list is saved as a list template or when the site to which the list belongs is saved as a site template.</summary>
	/// <returns>true if the content of the list is included in the list or site template; otherwise, false.</returns>
	public bool ExcludeFromTemplate
	{
		get
		{
			bool flag = false;
			if (HasExternalDataSource)
			{
				return true;
			}
			return (Flags & 0x2000) != 0;
		}
		internal set
		{
			if (!HasExternalDataSource)
			{
				if (value)
				{
					Flags |= 8192uL;
					m_ListAttributesDict["DontSaveInTemplate"] = true;
				}
				else
				{
					Flags &= 18446744073709543423uL;
					m_ListAttributesDict["DontSaveInTemplate"] = false;
				}
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the list is hidden.</summary>
	/// <returns>true if the list is hidden; otherwise, false. The default value is false.</returns>
	[ClientCallable]
	public bool Hidden
	{
		get
		{
			bool flag = false;
			object obj = m_ListAttributesDict["HiddenList"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return (Flags & 0x100) != 0;
		}
		set
		{
			if (value)
			{
				Flags |= 256uL;
				OnQuickLaunch = false;
			}
			else
			{
				Flags &= 18446744073709551359uL;
			}
			m_ListAttributesDict["HiddenList"] = value;
		}
	}

	private bool CanOpenFileAsync
	{
		get
		{
			if (IsZeroRoundTripDisabledOnFarm() || (IrmEnabled && SPIrmSettingsHelper.IsSiteSubscriptionIrmEnabled(ParentWeb.Site)) || ForceCheckout)
			{
				return false;
			}
			return true;
		}
	}

	internal bool EffectiveExcludeFromOfflineClient
	{
		get
		{
			if (ParentWeb.SiteSubscriptionSettingsCache.ExcludeOfflineClient)
			{
				return true;
			}
			return ExcludeFromOfflineClient;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool ExcludeFromOfflineClient
	{
		get
		{
			bool flag = false;
			object obj = m_ListAttributesDict["ExcludeFromOfflineClient"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return (Flags & 0x2000000000000L) != 0;
		}
		set
		{
			if (HasExternalDataSource && value != ExcludeFromOfflineClient)
			{
				string text = SPResource.GetString(CultureInfo.CurrentUICulture, "ExternalDataLists_UnsupportedExcludeFromOfflineClientValue", value);
				ULS.SendTraceTag(1651521389u, ULSCat.msoulscat_WSS_Fields, ULSTraceLevel.High, text);
				throw new NotSupportedException(text);
			}
			if (value)
			{
				Flags |= 562949953421312uL;
			}
			else
			{
				Flags &= 18446181123756130303uL;
			}
			m_ListAttributesDict["ExcludeFromOfflineClient"] = value;
		}
	}

	[ClientCallableProperty]
	public bool IsApplicationList
	{
		get
		{
			bool flag = false;
			object obj = m_ListAttributesDict["IsApplicationList"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return (Flags & 0x10000000000000L) != 0;
		}
		set
		{
			if (value)
			{
				Flags |= 4503599627370496uL;
			}
			else
			{
				Flags &= 18442240474082181119uL;
			}
			m_ListAttributesDict["IsApplicationList"] = value;
		}
	}

	[ClientCallableProperty(Name = "IsCatalog")]
	internal virtual bool IsCatalog_Client => false;

	[ClientCallable]
	public bool IsPrivate => (Flags & 0x20000) != 0;

	/// <summary>Returns true if the list supports content types.  </summary>
	/// <returns>true if the list supports content types; otherwise, false.</returns>
	[ClientCallable]
	public bool AllowContentTypes
	{
		get
		{
			bool flag = true;
			if (BaseTemplate == SPListTemplateType.Survey || BaseTemplate == SPListTemplateType.ListTemplateCatalog || BaseTemplate == SPListTemplateType.SolutionCatalog || BaseTemplate == SPListTemplateType.WebPartCatalog || BaseTemplate == SPListTemplateType.WebTemplateCatalog || BaseTemplate == SPListTemplateType.Meetings || BaseTemplate == SPListTemplateType.MeetingObjective || BaseTemplate == SPListTemplateType.MeetingUser || BaseTemplate == SPListTemplateType.Agenda || BaseTemplate == SPListTemplateType.TextBox || BaseTemplate == SPListTemplateType.Decision || BaseTemplate == SPListTemplateType.ThingsToBring || BaseTemplate == SPListTemplateType.HomePageLibrary || HasExternalDataSource)
			{
				return false;
			}
			return (Flags & 0x2000000000L) == 0;
		}
	}

	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.ServerRelativeUrl)]
	[ClientCallableProperty(Name = "DocumentTemplateUrl")]
	internal virtual string DocumentTemplateUrl_Client
	{
		get
		{
			return null;
		}
		set
		{
		}
	}

	/// <summary>Gets or sets a Boolean value specifying whether content types are enabled for the list.</summary>
	/// <returns>true if content types are enabled for the list; otherwise, false.</returns>
	[ClientCallable]
	public bool ContentTypesEnabled
	{
		get
		{
			return (Flags & 0x400000) != 0;
		}
		set
		{
			if (value && !AllowContentTypes)
			{
				throw new InvalidOperationException("This list does not allow content types");
			}
			if (value)
			{
				Flags |= 4194304uL;
			}
			else
			{
				Flags &= 18446744073705357311uL;
			}
			m_ListAttributesDict["EnableContentTypes"] = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the list in a Meeting Workspace site contains data for multiple meeting instances within the site.</summary>
	/// <returns>true if the list contains data for multiple meeting instances; otherwise, false.</returns>
	[ClientCallable]
	public bool MultipleDataList
	{
		get
		{
			object obj = m_ListAttributesDict["GlobalMtgDataList"];
			if (obj != null)
			{
				return !(bool)obj;
			}
			return (Flags & 0x20) != 0;
		}
		set
		{
			if (value)
			{
				Flags |= 32uL;
			}
			else
			{
				Flags &= 18446744073709551583uL;
			}
			m_ListAttributesDict["GlobalMtgDataList"] = !value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the option to allow users to reorder items in the list is available on the Edit View page for the list.</summary>
	/// <returns>true if the option is available on the Edit View page; otherwise, false.</returns>
	public bool Ordered
	{
		get
		{
			object obj = m_ListAttributesDict["OrderedList"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return (Flags & 1) != 0;
		}
		set
		{
			if (BaseType != SPBaseType.GenericList)
			{
				throw new NotSupportedException();
			}
			if (value)
			{
				Flags |= 1uL;
			}
			else
			{
				Flags &= 18446744073709551614uL;
			}
			m_ListAttributesDict["OrderedList"] = value;
		}
	}

	public bool RootWebOnly
	{
		get
		{
			return (Flags & 0x4000) != 0;
		}
		set
		{
			if (value && ParentWeb != ParentWeb.Site.RootWeb)
			{
				throw new NotSupportedException();
			}
			if (value)
			{
				Flags |= 16384uL;
			}
			else
			{
				Flags &= 18446744073709535231uL;
			}
			m_ListAttributesDict["RootWebOnly"] = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the option to allow users to request access to the list is available.</summary>
	/// <returns>true if the request access option is available; otherwise, false.</returns>
	public bool RequestAccessEnabled
	{
		get
		{
			return (Flags & 0x200) == 0;
		}
		set
		{
			SPWeb parentWeb = ParentWeb;
			if (value)
			{
				if (!parentWeb.Site.WebApplication.RequestAccessEnabled)
				{
					throw new NotSupportedException(SPResource.GetString("EmailServiceNotConfigured"));
				}
				if (SPWebService.ContentService.CreateActiveDirectoryAccounts)
				{
					throw new NotSupportedException(SPResource.GetString("RequestAccessNotAllowedOnVirtualServer"));
				}
				if (!parentWeb.RequestAccessEnabled)
				{
					throw new NotSupportedException(SPResource.GetString("RequestAccessNotAllowedOnWebSite"));
				}
				if (!HasUniqueRoleAssignments)
				{
					throw new InvalidOperationException(SPResource.GetString("ErrorInheritedPermissions"));
				}
			}
			SPSecurity.SetListInHttpContext(HttpContext.Current, InternalName);
			parentWeb.Request.SetRequestAccessInfo(parentWeb.Url, InternalName, 1u, value, null);
			if (value)
			{
				Flags &= 4294966783uL;
			}
			else
			{
				Flags |= 512uL;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether names of users are shown in the results of the survey.</summary>
	/// <returns>true if user names are shown; otherwise, false.</returns>
	public bool ShowUser
	{
		get
		{
			object obj = m_ListAttributesDict["showUsernames"];
			if (obj != null)
			{
				return (string)obj == "on";
			}
			return (Flags & 0x1000) != 0;
		}
		set
		{
			if (value)
			{
				Flags |= 4096uL;
				m_ListAttributesDict["showUsernames"] = "on";
			}
			else
			{
				Flags &= 18446744073709547519uL;
				m_ListAttributesDict["showUsernames"] = "off";
			}
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool EnablePeopleSelector
	{
		get
		{
			object obj = m_ListAttributesDict["enablePeopleSelector"];
			if (obj != null)
			{
				return (string)obj == "TRUE";
			}
			return (Flags & 0x80000000000L) != 0;
		}
		set
		{
			bool enablePeopleSelector = EnablePeopleSelector;
			if (!m_bSelectorsDirty)
			{
				m_bSelectorsDirty = enablePeopleSelector != value;
			}
			string text = "TRUE";
			if (value)
			{
				Flags |= 8796093022208uL;
				text = "TRUE";
			}
			else
			{
				Flags &= 18446735277616529407uL;
				text = "FALSE";
			}
			m_ListAttributesDict["enablePeopleSelector"] = text;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool EnableResourceSelector
	{
		get
		{
			object obj = m_ListAttributesDict["enableResourceSelector"];
			if (obj != null)
			{
				return (string)obj == "TRUE";
			}
			return (Flags & 0x200000000000L) != 0;
		}
		set
		{
			bool enableResourceSelector = EnableResourceSelector;
			if (!m_bSelectorsDirty)
			{
				m_bSelectorsDirty = enableResourceSelector != value;
			}
			string text = "TRUE";
			if (value)
			{
				Flags |= 35184372088832uL;
				text = "TRUE";
			}
			else
			{
				Flags &= 18446708889337462783uL;
				text = "FALSE";
			}
			m_ListAttributesDict["enableResourceSelector"] = text;
		}
	}

	/// <summary>Gets or sets a Boolean value specifying whether everyone can view documents in the document library or attachments to items in the list.</summary>
	/// <returns>true if the documents or attachments can be viewed by everyone; otherwise, false.</returns>
	public bool AllowEveryoneViewItems
	{
		get
		{
			object obj = m_ListAttributesDict["AllowEveryoneViewItems"];
			if (obj != null)
			{
				return (string)obj == "TRUE";
			}
			return (Flags & 0x2000000) != 0;
		}
		set
		{
			if (value)
			{
				Flags |= 33554432uL;
				m_ListAttributesDict["AllowEveryoneViewItems"] = "TRUE";
			}
			else
			{
				Flags &= 18446744073675997183uL;
				m_ListAttributesDict["AllowEveryoneViewItems"] = "FALSE";
			}
		}
	}

	/// <summary>Gets or sets the Read security setting for the list.</summary>
	/// <returns>A 32-bit integer that indicates the Read security setting. Possible values include the following: 1 - All users have Read access to all items. 2 - Users have Read access only to items that they create.</returns>
	public int ReadSecurity
	{
		get
		{
			object obj = m_ListAttributesDict["ReadSecurity"];
			if (obj != null)
			{
				return (int)obj;
			}
			EnsurePropsFresh();
			return (int)m_arrListProps[23u, m_iRow];
		}
		set
		{
			CheckPermissions(SPBasePermissions.CancelCheckout);
			if (value == 1 || value == 2)
			{
				m_arrListProps[23u, m_iRow] = value;
				m_ListAttributesDict["ReadSecurity"] = value;
				return;
			}
			throw new ArgumentException();
		}
	}

	/// <summary>Gets or sets the Write security setting for the list.</summary>
	/// <returns>A 32-bit integer that specifies the Write security setting. Possible values include the following: 1 — All users can modify all items. 2 — Users can modify only items that they create. 4 — Users cannot modify any list item.</returns>
	public int WriteSecurity
	{
		get
		{
			object obj = m_ListAttributesDict["WriteSecurity"];
			if (obj != null)
			{
				return (int)obj;
			}
			EnsurePropsFresh();
			return (int)m_arrListProps[24u, m_iRow];
		}
		set
		{
			CheckPermissions(SPBasePermissions.CancelCheckout);
			if (value == 1 || value == 2 || value == 4)
			{
				m_arrListProps[24u, m_iRow] = value;
				m_ListAttributesDict["WriteSecurity"] = value;
				return;
			}
			throw new ArgumentException();
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the list appears on the Quick Launch of the home page.</summary>
	/// <returns>true if the list appears on the Quick Launch area of the homepage; otherwise, false.</returns>
	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public bool OnQuickLaunch
	{
		get
		{
			if (!m_bOnQuickLaunchInited)
			{
				string defaultViewUrl = DefaultViewUrl;
				if (defaultViewUrl == "")
				{
					m_bOnQuickLaunch = false;
				}
				else
				{
					SPSecurity.SetListInHttpContext(HttpContext.Current, InternalName);
					SPWeb parentWeb = ParentWeb;
					SPListTemplate serverTemplate = ServerTemplate;
					if (serverTemplate != null && serverTemplate.UseRootFolderForNavigation)
					{
						m_bOnQuickLaunch = parentWeb.Request.NavStructContainsPage(parentWeb.Url, RootFolderUrl);
					}
					else
					{
						m_bOnQuickLaunch = parentWeb.Request.NavStructContainsPage(parentWeb.Url, DefaultViewUrl);
					}
				}
				m_bOnQuickLaunchInited = true;
			}
			return m_bOnQuickLaunch;
		}
		set
		{
			m_bOnQuickLaunch = value;
			m_bOnQuickLaunchInited = true;
			if (value)
			{
				Hidden = false;
			}
			m_ListAttributesDict["displayOnLeft"] = (value ? "TRUE" : "FALSE");
		}
	}

	/// <summary>Gets or sets a Boolean value specifying whether e-mail notification is enabled for the list.</summary>
	/// <returns>true if e-mail notification is enabled for the list; otherwise, false.</returns>
	public bool EnableAssignToEmail
	{
		get
		{
			object obj = m_ListAttributesDict["EnableAssignToEmail"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return (Flags & 0x40) != 0;
		}
		set
		{
			if (value)
			{
				Flags |= 64uL;
			}
			else
			{
				Flags &= 18446744073709551551uL;
			}
			m_ListAttributesDict["EnableAssignToEmail"] = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether RSS syndication is enabled for the list.</summary>
	/// <returns>true if RSS syndication is enabled for the list; otherwise, false.</returns>
	public bool EnableSyndication
	{
		get
		{
			return (Flags & 0x4000000000L) == 0;
		}
		set
		{
			if (!value)
			{
				Flags |= 274877906944uL;
				m_ListAttributesDict["syndicationDisabled"] = "on";
				return;
			}
			if (HasExternalDataSource)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("EnableSyndication", value, GetType());
			}
			Flags &= 18446743798831644671uL;
			m_ListAttributesDict["syndicationDisabled"] = "off";
		}
	}

	/// <summary>Gets a Boolean value that specifies whether the list allows RSS feeds.</summary>
	/// <returns>true if RSS feeds are allowed; otherwise, false.</returns>
	public bool AllowRssFeeds
	{
		get
		{
			if (ParentWeb.AllowRssFeeds)
			{
				return EnableSyndication;
			}
			return false;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether Information Rights Management (IRM) is enabled for the list.</summary>
	/// <returns>true if IRM is enabled; otherwise, false.</returns>
	[ClientCallable]
	public bool IrmEnabled
	{
		get
		{
			return (Flags & 0x8000000000L) != 0;
		}
		[ClientCallableExceptionConstraint(FixedId = "a", Condition = "External list does not support setting the IrmEnabled property.", ErrorType = typeof(NotSupportedException))]
		set
		{
			if (value)
			{
				if (HasExternalDataSource)
				{
					SPExternalList.ThrowNotSupportedValueForSetter("IrmEnabled", value, GetType());
				}
				Flags |= 549755813888uL;
			}
			else
			{
				Flags &= 18446743523953737727uL;
			}
			m_ListAttributesDict["IrmEnabled"] = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether Information Rights Management (IRM) expiration is enabled for the list.</summary>
	/// <returns>true if IRM expiration is enabled; otherwise, false.</returns>
	[ClientCallable]
	public bool IrmExpire
	{
		get
		{
			if (IrmEnabled)
			{
				return (Flags & 0x10000000000L) != 0;
			}
			return false;
		}
		[ClientCallableExceptionConstraint(FixedId = "a", Condition = "External list does not support setting the IrmExpire property.", ErrorType = typeof(NotSupportedException))]
		set
		{
			if (value)
			{
				if (HasExternalDataSource)
				{
					SPExternalList.ThrowNotSupportedValueForSetter("IrmExpire", value, GetType());
				}
				Flags |= 1099511627776uL;
			}
			else
			{
				Flags &= 18446742974197923839uL;
			}
			m_ListAttributesDict["IrmExpire"] = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether Information Rights Management (IRM) rejection is enabled for the list.</summary>
	/// <returns>true if IRM rejection is enabled; otherwise, false.</returns>
	[ClientCallable]
	public bool IrmReject
	{
		get
		{
			if (IrmEnabled)
			{
				return (Flags & 0x20000000000L) != 0;
			}
			return false;
		}
		[ClientCallableExceptionConstraint(FixedId = "a", Condition = "External list does not support setting the IrmReject property.", ErrorType = typeof(NotSupportedException))]
		set
		{
			if (value)
			{
				if (HasExternalDataSource)
				{
					SPExternalList.ThrowNotSupportedValueForSetter("IrmReject", value, GetType());
				}
				Flags |= 2199023255552uL;
			}
			else
			{
				Flags &= 18446741874686296063uL;
			}
			m_ListAttributesDict["IrmReject"] = value;
		}
	}

	/// <summary>Gets or sets a Boolean value specifying whether schema caching is enabled for the list.</summary>
	/// <returns>true if schema caching is enabled; otherwise, false.</returns>
	public bool EnableSchemaCaching
	{
		get
		{
			object obj = m_ListAttributesDict["CacheSchema"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return (Flags & 0x200000000L) != 0;
		}
		set
		{
			if (value)
			{
				Flags |= 8589934592uL;
				m_ListAttributesDict["CacheSchema"] = "TRUE";
			}
			else
			{
				Flags &= 18446744065119617023uL;
				m_ListAttributesDict["CacheSchema"] = "FALSE";
			}
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPCalculationOptions CalculationOptions
	{
		get
		{
			SPCalculationOptions sPCalculationOptions = SPCalculationOptions.None;
			if ((Flags & 0x800000000000L) != 0)
			{
				sPCalculationOptions |= SPCalculationOptions.PreserveEmptyValues;
			}
			if ((Flags & 0x100000000000000L) != 0)
			{
				sPCalculationOptions |= SPCalculationOptions.StrictTypeCoercion;
			}
			return sPCalculationOptions;
		}
		set
		{
			if (value != SPCalculationOptions.None && HasExternalDataSource)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("CalculationOptions", value, GetType());
			}
			if ((value & SPCalculationOptions.PreserveEmptyValues) != SPCalculationOptions.None)
			{
				Flags |= 140737488355328uL;
				m_ListAttributesDict["PreserveEmptyValues"] = "TRUE";
			}
			else
			{
				Flags &= 18446603336221196287uL;
				m_ListAttributesDict["PreserveEmptyValues"] = "FALSE";
			}
			if ((value & SPCalculationOptions.StrictTypeCoercion) != SPCalculationOptions.None)
			{
				Flags |= 72057594037927936uL;
				m_ListAttributesDict["StrictTypeCoercion"] = "TRUE";
			}
			else
			{
				Flags &= 18374686479671623679uL;
				m_ListAttributesDict["StrictTypeCoercion"] = "FALSE";
			}
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool DisableGridEditing
	{
		get
		{
			object obj = m_ListAttributesDict["DisableGridEditing"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return (Flags & 0x20000000000000L) != 0;
		}
		set
		{
			if (value)
			{
				Flags |= 9007199254740992uL;
			}
			else
			{
				if (HasExternalDataSource)
				{
					SPExternalList.ThrowNotSupportedValueForSetter("DisableGridEditing", value, GetType());
				}
				Flags &= 18437736874454810623uL;
			}
			m_ListAttributesDict["DisableGridEditing"] = value;
		}
	}

	[ClientCallableProperty(SetProperty = false, ExcludeFromDefaultRetrieve = true)]
	public SPBrowserFileHandling BrowserFileHandling
	{
		get
		{
			bool flag = false;
			object obj = m_ListAttributesDict["BrowserFileHandling"];
			if (!((obj == null) ? (0 != (Flags & 0x40000000000000L)) : (!string.Equals((string)obj, "permissive", StringComparison.Ordinal))))
			{
				return SPBrowserFileHandling.Permissive;
			}
			return SPBrowserFileHandling.Strict;
		}
		[ClientCallableExceptionConstraint(FixedId = "1", ErrorType = typeof(ArgumentException), Condition = "The specified value MUST be SPBrowserFileHandling.Permissive or SPBrowserFileHandling.Strict")]
		set
		{
			switch (value)
			{
			case SPBrowserFileHandling.Permissive:
				Flags |= 18014398509481984uL;
				m_ListAttributesDict["BrowserFileHandling"] = "permissive";
				break;
			case SPBrowserFileHandling.Strict:
				Flags &= 18428729675200069631uL;
				m_ListAttributesDict["BrowserFileHandling"] = "strict";
				break;
			default:
				throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentException("value");
			}
		}
	}

	public bool NeedUpdateSiteClientTag
	{
		get
		{
			object obj = m_ListAttributesDict["NeedUpdateSiteClientTag"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return 0 != (Flags & 0x400000000000000L);
		}
		set
		{
			if (value)
			{
				Flags |= 288230376151711744uL;
			}
			else
			{
				Flags &= 18158513697557839871uL;
			}
			m_ListAttributesDict["NeedUpdateSiteClientTag"] = value;
		}
	}

	[ClientCallable]
	public string EntityTypeName
	{
		get
		{
			if (m_entityTypeName == null)
			{
				m_entityTypeName = SPListItemEntityMetadata.GetListEntityTypeName(this);
			}
			return m_entityTypeName;
		}
	}

	[ClientCallable]
	public string ListItemEntityTypeFullName => "SP.Data." + EntityTypeName + "Item";

	public bool NavigateForFormsPages
	{
		get
		{
			object obj = m_ListAttributesDict["NavigateForFormsPages"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return 0 != (Flags & 0x80000000000000L);
		}
		set
		{
			if (value)
			{
				Flags |= 36028797018963968uL;
			}
			else
			{
				Flags &= 18410715276690587647uL;
			}
			m_ListAttributesDict["NavigateForFormsPages"] = value;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool EnforceDataValidation
	{
		get
		{
			if (m_ListAttributesDict["EnforceDataValidation"] is string a)
			{
				return string.Equals(a, "TRUE", StringComparison.Ordinal);
			}
			return (Flags & 0x4000000000000L) != 0;
		}
		set
		{
			if (value)
			{
				if (HasExternalDataSource)
				{
					SPExternalList.ThrowNotSupportedValueForSetter("EnforceDataValidation", value, GetType());
				}
				Flags |= 1125899906842624uL;
				m_ListAttributesDict["EnforceDataValidation"] = "TRUE";
			}
			else
			{
				Flags &= 18445618173802708991uL;
				m_ListAttributesDict["EnforceDataValidation"] = "FALSE";
			}
		}
	}

	public bool ReadOnlyUI
	{
		get
		{
			object obj = m_ListAttributesDict["ReadOnlyUI"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return (Flags & 0x800000000000000L) != 0;
		}
		set
		{
			if (value)
			{
				Flags |= 576460752303423488uL;
			}
			else
			{
				Flags &= 17870283321406128127uL;
			}
			m_ListAttributesDict["ReadOnlyUI"] = value;
		}
	}

	public bool IncludedInMyFilesScope
	{
		get
		{
			object obj = m_ListAttributesDict["IncludedInMyFilesScope"];
			if (obj != null)
			{
				bool result = false;
				if (!bool.TryParse(obj.ToString(), out result))
				{
					ULS.SendTraceTag(4863317u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Unexpected value '{0}' found for '{1}' attibute for listId '{2}'", obj, "IncludedInMyFilesScope", ID);
				}
				return result;
			}
			return (Flags & 0x2000000000000000L) != 0;
		}
		set
		{
			if (ParentWeb.WebTemplateId == 21 && BaseTemplate == SPListTemplateType.MySiteDocumentLibrary)
			{
				if (value)
				{
					Flags |= 2305843009213693952uL;
				}
				else
				{
					if (!value)
					{
						ULS.SendTraceTag(4863318u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Setting IncludedInMyFilesScope to 'true' for list [Id = '{0}', WebId = '{1}', ListTemplate = '{2}', WebTemplate = '{3}']", ID, ParentWeb.ID, BaseTemplate, ParentWeb.WebTemplateId);
					}
					Flags |= 2305843009213693952uL;
					value = true;
				}
			}
			else
			{
				if (value)
				{
					ULS.SendTraceTag(4863319u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "IncludedInMyFilesScope cannot be set to 'true' for list [Id = '{0}', WebId = '{1}', ListTemplate = '{2}', WebTemplate = '{3}']", ID, ParentWeb.ID, BaseTemplate, ParentWeb.WebTemplateId);
					throw new NotSupportedException();
				}
				Flags &= 16140901064495857663uL;
			}
			m_ListAttributesDict["IncludedInMyFilesScope"] = value;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	internal bool UnrestrictedUpdate
	{
		get
		{
			if (!m_bUnrestrictedUpdateInited && ParentWeb.CurrentUser != null && ParentWeb.CurrentUser.ID == 1073741823)
			{
				m_bUnrestrictedUpdate = true;
			}
			return m_bUnrestrictedUpdate;
		}
		set
		{
			m_bUnrestrictedUpdate = value;
		}
	}

	public bool RestrictUserUpdates
	{
		get
		{
			object obj = m_ListAttributesDict["RestrictUserUpdates"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return (Flags & 0x1000000000000000L) != 0;
		}
		set
		{
			if (value && BaseType == SPBaseType.DocumentLibrary)
			{
				throw new NotSupportedException();
			}
			if (((RestrictUserUpdates && !value) || (!RestrictUserUpdates && value)) && !UnrestrictedUpdate && ItemCount != 0)
			{
				throw new NotSupportedException();
			}
			if (value)
			{
				Flags |= 1152921504606846976uL;
			}
			else
			{
				Flags &= 17293822569102704639uL;
			}
			m_ListAttributesDict["RestrictUserUpdates"] = value;
		}
	}

	internal override SPSecurableObjectImpl SecurableObjectImpl
	{
		get
		{
			if (m_SecurableObjectImpl == null)
			{
				Guid guid = (Guid)m_arrListProps[33u, m_iRow];
				bool hasUniquePerm = guid != ParentWeb.RoleAssignments.Id;
				m_SecurableObjectImpl = new SPSecurableObjectImpl(ParentWeb, this, guid, InternalName, hasUniquePerm, SPObjectType.List, InternalName);
			}
			return m_SecurableObjectImpl;
		}
	}

	/// <summary>Gets an opaque object that represents the raw access control list (ACL) information for the list. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPReusableAcl" /> object that represents the raw ACL information.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override SPReusableAcl ReusableAcl => GetReusableAcl(requirePermissionCheck: true, useCache: false);

	internal string RootFolderUrl
	{
		get
		{
			EnsurePropsFresh();
			string text = (string)m_arrListProps[22u, m_iRow];
			if (text == null || text.Length == 0)
			{
				SPListCollection sPListCollection = new SPListCollection(ParentWeb);
				text = sPListCollection[ID].RootFolderUrl;
				m_arrListProps[22u, m_iRow] = text;
			}
			return text;
		}
	}

	internal Guid RootFolderUniqueId
	{
		get
		{
			EnsurePropsFresh();
			return (Guid)m_arrListProps[47u, m_iRow];
		}
	}

	internal Hashtable Properties => RootFolder.Properties;

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public ISet<string> IndexedRootFolderPropertyKeys => RootFolder.IndexedPropertyKeys;

	/// <summary>Gets or sets the alert template that is used by the list.   </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPAlertTemplate" /> object that represents the alert template.</returns>
	public SPAlertTemplate AlertTemplate
	{
		get
		{
			SPAlertTemplateCollection sPAlertTemplateCollection = new SPAlertTemplateCollection((SPWebService)m_Lists.Web.Site.WebApplication.Parent);
			SPAlertTemplate sPAlertTemplate = null;
			if (m_bAlertTemplateIdDirty)
			{
				sPAlertTemplate = sPAlertTemplateCollection[m_strAlertTemplateName];
			}
			else if (Properties["vti_AlertTemplateName"] != null)
			{
				string text = (string)Properties["vti_AlertTemplateName"];
				if (!string.IsNullOrEmpty(text))
				{
					sPAlertTemplate = sPAlertTemplateCollection[text];
				}
			}
			if (sPAlertTemplate == null)
			{
				sPAlertTemplate = sPAlertTemplateCollection.GetDefaultTemplateOnBaseListType(BaseTemplate, SPAlertDeliveryChannels.Email);
			}
			if (sPAlertTemplate == null)
			{
				SPListTemplateType sPListTemplateType = SPListTemplateType.InvalidType;
				switch (BaseType)
				{
				case SPBaseType.GenericList:
					sPListTemplateType = SPListTemplateType.GenericList;
					break;
				case SPBaseType.DocumentLibrary:
					sPListTemplateType = SPListTemplateType.DocumentLibrary;
					break;
				case SPBaseType.DiscussionBoard:
					sPListTemplateType = SPListTemplateType.DiscussionBoard;
					break;
				case SPBaseType.Survey:
					sPListTemplateType = SPListTemplateType.Survey;
					break;
				case SPBaseType.Issue:
					sPListTemplateType = SPListTemplateType.IssueTracking;
					break;
				}
				if (sPListTemplateType != SPListTemplateType.InvalidType && sPListTemplateType != BaseTemplate)
				{
					sPAlertTemplate = sPAlertTemplateCollection.GetDefaultTemplateOnBaseListType(sPListTemplateType, SPAlertDeliveryChannels.Email);
				}
			}
			return sPAlertTemplate;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			m_strAlertTemplateName = value.Name;
			m_bAlertTemplateIdDirty = true;
			m_bMiscPropsDirty = true;
		}
	}

	public SPAlertTemplate SmsAlertTemplate
	{
		get
		{
			SPAlertTemplateCollection sPAlertTemplateCollection = new SPAlertTemplateCollection((SPWebService)m_Lists.Web.Site.WebApplication.Parent);
			SPAlertTemplate sPAlertTemplate = null;
			if (m_bSmsAlertTemplateIdDirty)
			{
				sPAlertTemplate = sPAlertTemplateCollection[m_strSmsAlertTemplateName];
			}
			else if (Properties["vti_SmsAlertTemplateName"] != null)
			{
				string text = (string)Properties["vti_SmsAlertTemplateName"];
				if (!string.IsNullOrEmpty(text))
				{
					sPAlertTemplate = sPAlertTemplateCollection[text];
				}
			}
			if (sPAlertTemplate == null)
			{
				sPAlertTemplate = sPAlertTemplateCollection.GetDefaultTemplateOnBaseListType(BaseTemplate, SPAlertDeliveryChannels.Sms);
			}
			if (sPAlertTemplate == null)
			{
				SPListTemplateType sPListTemplateType = SPListTemplateType.InvalidType;
				switch (BaseType)
				{
				case SPBaseType.GenericList:
					sPListTemplateType = SPListTemplateType.GenericList;
					break;
				case SPBaseType.DocumentLibrary:
					sPListTemplateType = SPListTemplateType.DocumentLibrary;
					break;
				case SPBaseType.DiscussionBoard:
					sPListTemplateType = SPListTemplateType.DiscussionBoard;
					break;
				case SPBaseType.Survey:
					sPListTemplateType = SPListTemplateType.Survey;
					break;
				case SPBaseType.Issue:
					sPListTemplateType = SPListTemplateType.IssueTracking;
					break;
				}
				if (sPListTemplateType != SPListTemplateType.InvalidType && sPListTemplateType != BaseTemplate)
				{
					sPAlertTemplate = sPAlertTemplateCollection.GetDefaultTemplateOnBaseListType(sPListTemplateType, SPAlertDeliveryChannels.Sms);
				}
			}
			return sPAlertTemplate;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			m_strSmsAlertTemplateName = value.Name;
			m_bSmsAlertTemplateIdDirty = true;
			m_bMiscPropsDirty = true;
		}
	}

	/// <summary>Gets or sets a Boolean value specifying whether crawling is enabled for the list.</summary>
	/// <returns>true if crawling is not enabled; otherwise, false.</returns>
	[ClientCallableProperty]
	public bool NoCrawl
	{
		get
		{
			object obj = m_ListAttributesDict["NoCrawl"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return (Flags & 0x800000000L) != 0;
		}
		[ClientCallableExceptionConstraint(FixedId = "a", Condition = "External list does not support setting the \"NoCrawl\" property to \"true\".", ErrorType = typeof(NotSupportedException))]
		set
		{
			if (value)
			{
				Flags |= 34359738368uL;
			}
			else
			{
				if (HasExternalDataSource)
				{
					SPExternalList.ThrowNotSupportedValueForSetter("NoCrawl", value, GetType());
				}
				Flags &= 18446744039349813247uL;
			}
			m_ListAttributesDict["NoCrawl"] = value;
		}
	}

	[ClientCallable]
	public bool ParserDisabled
	{
		get
		{
			object obj = m_ListAttributesDict["ParserDisabled"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return (Flags2 & 1) != 0;
		}
		set
		{
			if (HasExternalDataSource)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("ParserEnabled", value, GetType());
			}
			if (value)
			{
				Flags2 |= 1uL;
			}
			else
			{
				Flags2 &= 18446744073709551614uL;
			}
			m_ListAttributesDict["ParserDisabled"] = value;
		}
	}

	[ClientCallableProperty]
	public bool CrawlNonDefaultViews
	{
		get
		{
			object obj = m_ListAttributesDict["CrawlNonDefaultViews"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return (Flags2 & 2) != 0;
		}
		[ClientCallableExceptionConstraint(FixedId = "a", Condition = "External list does not support setting the \"CrawlNonDefaultViews\" property to \"true\".", ErrorType = typeof(NotSupportedException))]
		set
		{
			if (value)
			{
				Flags2 |= 2uL;
			}
			else
			{
				if (HasExternalDataSource)
				{
					SPExternalList.ThrowNotSupportedValueForSetter("CrawlNonDefaultViews", value, GetType());
				}
				Flags2 &= 18446744073709551613uL;
			}
			m_ListAttributesDict["CrawlNonDefaultViews"] = value;
		}
	}

	[ClientCallableProperty(SetProperty = false)]
	public bool FileSavePostProcessingEnabled
	{
		get
		{
			object obj = m_ListAttributesDict["FileSavePostProcessingEnabled"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return (Flags2 & 8) != 0;
		}
		set
		{
			if (HasExternalDataSource)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("FileSavePostProcessingEnabled", value, GetType());
			}
			if (value)
			{
				Flags2 |= 8uL;
			}
			else
			{
				Flags2 &= 18446744073709551607uL;
			}
			m_ListAttributesDict["FileSavePostProcessingEnabled"] = value;
		}
	}

	public bool Followable
	{
		get
		{
			object obj = m_ListAttributesDict["Followable"];
			if (obj != null)
			{
				return (bool)obj;
			}
			EnsurePropsFresh();
			return (bool)m_arrListProps[40u, m_iRow];
		}
		set
		{
			if (value && HasExternalDataSource)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("Followable", value, GetType());
			}
			m_ListAttributesDict["Followable"] = value;
		}
	}

	/// <summary>Gets the audit log that is associated with the list.   </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPAudit" /> object that represents the audit log.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPAudit Audit
	{
		get
		{
			if (m_Audit == null)
			{
				m_Audit = new SPAudit(ParentWeb, RootFolder.ServerRelativeUrl, SPAuditItemType.List, this);
			}
			return m_Audit;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether access to the template list is restricted.</summary>
	/// <returns>true if access to the template list is restricted; otherwise, false.</returns>
	public bool RestrictedTemplateList => (Flags & 0x40000000) != 0;

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 1023L, Sequence = 1)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull, Sequence = 0)]
	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public string ValidationFormula
	{
		get
		{
			string text = m_ListAttributesDict["ValidationFormula"] as string;
			if (text == null)
			{
				EnsureListsPlusPropertiesFresh();
				text = (string)m_arrListProps[41u, m_iRow];
			}
			return text;
		}
		set
		{
			value = ((!string.IsNullOrEmpty(value)) ? value.Trim() : string.Empty);
			if (value.Length > 0 && value[0] != '=')
			{
				value = "=" + value;
			}
			if ((long)value.Length > 1024L)
			{
				object[] resourceArgs = new object[1] { 1024L };
				Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(859060065u, ULSCat.msoulscat_WSS_General, "value", typeof(ArgumentException), "ValidationFormulaLengthExceeded", resourceArgs);
			}
			m_ListAttributesDict["ValidationFormula"] = value;
			m_arrListProps[41u, m_iRow] = value;
		}
	}

	internal string ValidationFormulaWithFieldInternalNames
	{
		get
		{
			string validationFormula = ValidationFormula;
			if (string.IsNullOrEmpty(validationFormula))
			{
				return validationFormula;
			}
			try
			{
				SPWeb web = Lists.Web;
				return web.Request.CallCalcEngine(6, web.Url, InternalName, validationFormula, null);
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(291791u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Error converting item validation formula '{0}' from display to internal form for list {1}.  Exception: {2}", validationFormula, InternalName, ex);
				return null;
			}
		}
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 1024L, Sequence = 1)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull, Sequence = 0)]
	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public string ValidationMessage
	{
		get
		{
			string text = m_ListAttributesDict["ValidationMessage"] as string;
			if (text == null)
			{
				EnsureListsPlusPropertiesFresh();
				text = (string)m_arrListProps[42u, m_iRow];
			}
			return text;
		}
		set
		{
			value = ((!string.IsNullOrEmpty(value)) ? value.Trim() : string.Empty);
			if ((long)value.Length > 1024L)
			{
				object[] resourceArgs = new object[1] { 1024L };
				Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(859060066u, ULSCat.msoulscat_WSS_General, "value", typeof(ArgumentException), "ValidationMessageLengthExceeded", resourceArgs);
			}
			m_ListAttributesDict["ValidationMessage"] = value;
			m_arrListProps[42u, m_iRow] = value;
		}
	}

	public virtual Dictionary<string, object> ClientFormListData
	{
		get
		{
			if (m_listData == null)
			{
				m_listData = new Dictionary<string, object>();
				m_listData["Id"] = ID;
				m_listData["BaseType"] = BaseType;
				m_listData["Direction"] = Direction;
				m_listData["ListTemplateType"] = BaseTemplate;
				m_listData["DefaultItemOpen"] = DefaultItemOpen;
				m_listData["EnableVersioning"] = EnableVersioning;
			}
			return m_listData;
		}
	}

	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPInformationRightsManagementSettings InformationRightsManagementSettings
	{
		[ClientCallableExceptionConstraint(FixedId = "a", ErrorCode = -2146232832, Condition = "Picture library does not support Information Rights Management settings.", ErrorType = typeof(NotSupportedException))]
		get
		{
			if (BaseTemplate == SPListTemplateType.PictureLibrary)
			{
				throw new NotSupportedException(SPResource.GetString("NotSupportedTemplateType"));
			}
			return new SPInformationRightsManagementSettings(this);
		}
	}

	public bool EnableManagedIndexes
	{
		get
		{
			object obj = m_ListAttributesDict["DisableAutoIndex"];
			if (obj != null)
			{
				return !(bool)obj;
			}
			return (Flags & 0x4000000000000000L) == 0;
		}
		set
		{
			if (value)
			{
				Flags &= 13835058055282163711uL;
			}
			else
			{
				Flags |= 4611686018427387904uL;
			}
			m_ListAttributesDict["DisableAutoIndex"] = !value;
		}
	}

	/// <summary>Gets the content types that are associated with the list.  </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPContentTypeCollection" /> collection that contains the content types that are associated with the list.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public SPContentTypeCollection ContentTypes
	{
		get
		{
			if (m_ctcol == null)
			{
				m_ctcol = new SPContentTypeCollection(this);
			}
			return m_ctcol;
		}
	}

	internal IList<SPContentType> DefaultContentTypeOrder
	{
		get
		{
			IList<SPContentType> list = new List<SPContentType>();
			foreach (SPContentType contentType in ContentTypes)
			{
				if (contentType.IsAllowedInContentTypeOrder)
				{
					list.Add(contentType);
				}
			}
			return list;
		}
	}

	/// <summary>Gets the collection of event receivers that have been registered for the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPEventReceiverDefinitionCollection" /> object that represents the event receivers.</returns>
	[ClientCallable]
	public SPEventReceiverDefinitionCollection EventReceivers
	{
		get
		{
			if (m_eventReceivers == null)
			{
				m_eventReceivers = new SPEventReceiverDefinitionCollection(this);
			}
			return m_eventReceivers;
		}
	}

	/// <summary>Gets the change token that will be used in logging the next change to the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that represents the change token.</returns>
	[ClientCallable]
	public SPChangeToken CurrentChangeToken => new SPChangeToken(this);

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPSecurableObject" />.</returns>
	public override SPSecurableObject FirstUniqueAncestorSecurableObject
	{
		get
		{
			if (RoleAssignments.Id == ParentWeb.RoleAssignments.Id)
			{
				return ParentWeb.FirstUniqueAncestorSecurableObject;
			}
			return this;
		}
	}

	/// <summary>Gets the effective base permissions of the current user for the list, including their group membership and policies.  </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that specifies the base permissions that are available on the list for the current user.</returns>
	public override SPBasePermissions EffectiveBasePermissions
	{
		get
		{
			if (!m_bFetchedEffectivePermMask)
			{
				m_EffectivePermMask = GetEffectiveBasePermissions(includeExternalDataSourcePerms: true);
				m_bFetchedEffectivePermMask = true;
			}
			return m_EffectivePermMask | SPSecurity.PermissionsAdded.Permissions;
		}
	}

	public SPBasePermissions EffectiveBasePermissionsForUI
	{
		get
		{
			if (!ReadOnlyUI)
			{
				return EffectiveBasePermissions;
			}
			return (SPBasePermissions)((ulong)EffectiveBasePermissions & 0xFFFFFFFFFFFFFE61uL);
		}
	}

	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallableProperty(Name = "EffectiveBasePermissions", ExcludeFromDefaultRetrieve = true)]
	internal SPBasePermissions_Client EffectiveBasePermissions_Client => new SPBasePermissions_Client(EffectiveBasePermissions);

	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallableProperty(Name = "EffectiveBasePermissionsForUI", ExcludeFromDefaultRetrieve = true)]
	internal SPBasePermissions_Client EffectiveBasePermissionsForUI_Client => new SPBasePermissions_Client(EffectiveBasePermissionsForUI);

	/// <summary>Within an HTTP context, gets the effective base permissions for folders in the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> object that represents the permissions.</returns>
	public SPBasePermissions EffectiveFolderPermissions
	{
		get
		{
			EnsureCurrentFolderInfo();
			return m_EffectivePermMaskForCurrentFolder | SPSecurity.PermissionsAdded.Permissions;
		}
	}

	public SPBasePermissions EffectiveFolderPermissionsForUI
	{
		get
		{
			if (!ReadOnlyUI)
			{
				return EffectiveFolderPermissions;
			}
			return (SPBasePermissions)((ulong)EffectiveFolderPermissions & 0xFFFFFFFFFFFFFE61uL);
		}
	}

	/// <summary>Gets or sets a file name to use when copying an item in the list to another document library.</summary>
	/// <returns>A string that contains the file name.</returns>
	public string SendToLocationName
	{
		get
		{
			if (m_SendToLocationName == null)
			{
				SplitSendToLocationProperties();
			}
			return m_SendToLocationName;
		}
		set
		{
			if (value == null || value.Length > 255)
			{
				throw new ArgumentException();
			}
			m_bSendToLocationSet = true;
			m_SendToLocationName = value;
		}
	}

	/// <summary>Gets or sets a URL to use when copying an item in the list to another document library.</summary>
	/// <returns>A string that contains the URL.</returns>
	public string SendToLocationUrl
	{
		get
		{
			if (m_SendToLocationUrl == null)
			{
				SplitSendToLocationProperties();
			}
			return m_SendToLocationUrl;
		}
		set
		{
			if (value == null || value.Length > 255)
			{
				throw new ArgumentException();
			}
			m_SendToLocationUrl = value;
			m_bSendToLocationSet = true;
		}
	}

	internal string ResourceListId
	{
		get
		{
			SPFieldLookup resourcesField = GetResourcesField();
			return resourcesField.LookupList;
		}
		set
		{
			if (value != null)
			{
				SPList listById = Lists.GetListById(new Guid(value), bThrowException: false);
				if (listById == null)
				{
					ULS.SendTraceTag(912815989u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Specified list does not exist, the guid of the list is {0}", value);
				}
				else if (listById.BaseTemplate != SPListTemplateType.Facility)
				{
					Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(912816177u, ULSCat.msoulscat_WSS_General, "AcceptOnlyIdForResourceList", listById.BaseTemplate);
				}
			}
			SPFieldLookup resourcesField = GetResourcesField();
			ULS.SendTraceTag(3441434u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPList::ResourceListId_get() Setting value of ResourceListId for list {0} to {1}", ID, value);
			resourcesField.LookupList = value;
			resourcesField.Update();
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPFieldIndexCollection" />.</returns>
	public SPFieldIndexCollection FieldIndexes
	{
		get
		{
			if (m_fieldIndexes == null)
			{
				m_fieldIndexes = new SPFieldIndexCollection(this);
			}
			return m_fieldIndexes;
		}
	}

	internal string SyncType
	{
		get
		{
			string text = null;
			if (TemplateFeatureId != Guid.Empty)
			{
				int baseTemplate = (int)BaseTemplate;
				SPFeatureDefinition definition = SPFeatureDefinition.GetDefinition(TemplateFeatureId, null, Lists.Web);
				SPListTemplateElement featureListTemplateElement = SPElementProvider.GetFeatureListTemplateElement(TemplateFeatureId, definition, baseTemplate.ToString(CultureInfo.InvariantCulture), Lists.Web.LanguageCulture);
				text = featureListTemplateElement.SyncType;
			}
			if (text == null && AllowContentTypes)
			{
				if (BaseType == SPBaseType.DocumentLibrary)
				{
					text = "documents";
				}
				else if (BaseTemplate == SPListTemplateType.Events)
				{
					text = "calendar";
				}
				else if (BaseTemplate == SPListTemplateType.Contacts)
				{
					text = "contacts";
				}
				else if (IsTaskBasedList())
				{
					text = "tasks";
				}
				else if (BaseTemplate == SPListTemplateType.DiscussionBoard)
				{
					text = "discussions";
				}
			}
			return text;
		}
	}

	internal string EditFormUrl
	{
		get
		{
			if (m_strEditFormUrl == null)
			{
				m_strEditFormUrl = Forms[PAGETYPE.PAGE_EDITFORM].Url;
			}
			return m_strEditFormUrl;
		}
	}

	internal bool IsUserInformationList => ID.Equals(Lists.Web.UserInfoListId);

	internal int CurrentFolderId
	{
		get
		{
			EnsureCurrentFolderInfo();
			return m_CurrentFolderId;
		}
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string ListViewWebPartKey => "lvwpguid:" + SPHttpUtility.UrlKeyValueEncode(ID.ToString()) + ";" + SPHttpUtility.UrlKeyValueEncode(Title);

	internal string IdForUrlKeyValue
	{
		get
		{
			if (m_encodedListId == null)
			{
				m_encodedListId = SPHttpUtility.UrlKeyValueEncode(InternalName);
			}
			return m_encodedListId;
		}
	}

	internal int SearchVersion
	{
		get
		{
			object obj = Properties["vti_searchversion"];
			return (obj is int) ? ((int)obj) : 0;
		}
		set
		{
			Properties["vti_searchversion"] = value;
			m_bMiscPropsDirty = true;
		}
	}

	internal bool HasUpdatedTitle
	{
		get
		{
			object obj = Properties["vti_HasUpdatedTitle"];
			if (obj != null)
			{
				return true;
			}
			return false;
		}
		private set
		{
			Properties["vti_HasUpdatedTitle"] = 1;
			m_bMiscPropsDirty = true;
		}
	}

	internal static Hashtable TemplateTypeInfo
	{
		get
		{
			if (s_templateTypeInfo == null)
			{
				Hashtable hashtable = new Hashtable();
				hashtable.Add(SPDocumentTemplateType.Word, new DocumentTemplateInformation(SPDocumentTemplateType.Word, ".dotx", "word\\wdtmpl.dotx"));
				hashtable.Add(SPDocumentTemplateType.Excel, new DocumentTemplateInformation(SPDocumentTemplateType.Excel, ".xlsx", "xl\\xltmpl.xlsx"));
				hashtable.Add(SPDocumentTemplateType.PowerPoint, new DocumentTemplateInformation(SPDocumentTemplateType.PowerPoint, ".pptx", "ppt\\pptmpl.pptx"));
				hashtable.Add(SPDocumentTemplateType.OneNote, new DocumentTemplateInformation(SPDocumentTemplateType.OneNote, ".onepkg", "onenote\\template.onepkg"));
				hashtable.Add(SPDocumentTemplateType.ExcelForm, new DocumentTemplateInformation(SPDocumentTemplateType.ExcelForm, ".xlsx", "xl\\xltmpl.xlsx", SPWOPIAction.FormEdit));
				Interlocked.CompareExchange(ref s_templateTypeInfo, hashtable, null);
			}
			return s_templateTypeInfo;
		}
	}

	[ClientCallable]
	internal CreatablesInfo CreatablesInfo
	{
		get
		{
			if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.TouchAppDocCreation))
			{
				ULS.SendTraceTag(5646025u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "The TouchAppDocCreation flight is not enabled.");
				throw new NotSupportedException();
			}
			return new CreatablesInfo(this);
		}
	}

	internal SPList(SPListCollection lists, object[,] arrListProps, uint iRow)
	{
		m_Lists = lists;
		m_arrListProps = arrListProps;
		m_iRow = iRow;
		m_ListAttributesDict = new ListDictionary();
	}

	internal void SetViewsAsDirty()
	{
		m_Views = null;
		m_LightweightViews = null;
	}

	internal SPUserCustomActionCollection GetUserCustomActionsIfExists()
	{
		if (m_UserCustomActions == null && !HasListScopedUserCustomActions)
		{
			return null;
		}
		return UserCustomActions;
	}

	public SPListItemCollection GetItems(params string[] fields)
	{
		SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.Items.Filtered.Columns.Get");
		LogByTemplate(ListUsageKind.ItemsGet);
		if (fields == null)
		{
			throw new ArgumentNullException("fields");
		}
		StringBuilder stringBuilder = new StringBuilder();
		foreach (string text in fields)
		{
			if (text != null)
			{
				stringBuilder.Append("<FieldRef Name=\"" + text + "\"/>");
			}
		}
		SPQuery sPQuery = new SPQuery();
		sPQuery.ViewAttributes = "Scope=\"Recursive\"";
		sPQuery.ViewFields = stringBuilder.ToString();
		return GetItems(sPQuery);
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPListItem" />.</returns>
	public SPListItem AddItem()
	{
		SPQuery query = (HasExternalDataSource ? SPQuery.TrivialQueryExternalList : SPQuery.TrivialQuery);
		SPListItemCollection items = GetItems(query);
		return items.Add();
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPListItem" />.</returns>
	/// <param name="folderUrl"></param>
	/// <param name="underlyingObjectType"></param>
	public SPListItem AddItem(string folderUrl, SPFileSystemObjectType underlyingObjectType)
	{
		return AddItem(folderUrl, underlyingObjectType, null);
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPListItem" />.</returns>
	/// <param name="folderUrl"></param>
	/// <param name="underlyingObjectType"></param>
	/// <param name="leafName"></param>
	public SPListItem AddItem(string folderUrl, SPFileSystemObjectType underlyingObjectType, string leafName)
	{
		if (!string.IsNullOrEmpty(folderUrl))
		{
			folderUrl = ParentWeb.GetServerRelativeUrlFromUrl(folderUrl);
		}
		SPQuery trivialQuery = SPQuery.TrivialQuery;
		SPListItemCollection items = GetItems(trivialQuery);
		return items.Add(folderUrl, underlyingObjectType, leafName);
	}

	[ClientCallableMethod(ClientMethodEndCodeSnippet = "ret.InitFromCreationInformation({0});")]
	internal SPListItem AddItem(SPListItemCreationInformation parameters)
	{
		SPQuery trivialQueryUtc = SPQuery.TrivialQueryUtc;
		SPListItemCollection items = GetItems(trivialQueryUtc);
		return items.Add(parameters);
	}

	internal void GetPropertiesXml(XmlTextWriter w, bool bLocalizeUsingWebUICulture)
	{
		EnsurePropsFresh();
		w.WriteStartElement("List");
		uint num = 0u;
		while (true)
		{
			switch (num)
			{
			case 0u:
			case 1u:
			case 2u:
			case 3u:
			case 4u:
			case 5u:
			case 6u:
			case 7u:
			case 8u:
			case 9u:
			case 10u:
			case 11u:
			case 12u:
			case 13u:
			case 14u:
			case 15u:
			case 16u:
			case 17u:
			case 18u:
			case 19u:
			case 20u:
			case 21u:
			case 22u:
			case 23u:
			case 24u:
			case 25u:
			case 26u:
			case 27u:
			case 28u:
			case 29u:
			case 30u:
			case 31u:
			case 32u:
			case 33u:
			case 34u:
			case 35u:
			case 36u:
			case 37u:
			case 38u:
			case 39u:
			case 40u:
			case 45u:
			case 46u:
			case 47u:
			{
				string text = Convert.ToString((SPListCollection.ListsFields)num, CultureInfo.InvariantCulture);
				string text2 = "";
				HttpContext current = HttpContext.Current;
				text2 = ((current != null && current.Request != null && Microsoft.SharePoint.Utilities.SPUtility.IsMangoRequest(current.Request) && num == 10 && BaseTemplate == SPListTemplateType.MySiteDocumentLibrary) ? "101" : ((num == 1 && !m_Lists.m_bFetchedAllLists) ? DefaultViewUrl : (num switch
				{
					3u => InternalName, 
					19u => Convert.ToString(Flags32, CultureInfo.InvariantCulture), 
					_ => (!(m_arrListProps[num, m_iRow] is DateTime)) ? (num switch
					{
						4u => (!bLocalizeUsingWebUICulture) ? Title : ((string)m_arrListProps[4u, m_iRow]), 
						5u => (!bLocalizeUsingWebUICulture) ? Description : ((string)m_arrListProps[5u, m_iRow]), 
						_ => Convert.ToString(m_arrListProps[num, m_iRow], CultureInfo.InvariantCulture), 
					}) : Microsoft.SharePoint.Utilities.SPUtility.CreateSqlStringFromDateTime((DateTime)m_arrListProps[num, m_iRow]), 
				})));
				if (text == "Direction")
				{
					switch (text2)
					{
					case "0":
						text2 = "none";
						break;
					case "1":
						text2 = "ltr";
						break;
					case "2":
						text2 = "rtl";
						break;
					}
				}
				w.WriteAttributeString(text, text2);
				break;
			}
			case 41u:
			case 42u:
			case 43u:
			case 44u:
				break;
			default:
				SetAttributesForPropertiesXML(w);
				w.WriteEndElement();
				return;
			}
			num++;
		}
	}

	internal void GetSchemaXml(XmlTextWriter writer, bool bLocalizeUsingWebUICulture)
	{
		using SPChunkedStringBuffer buf = new SPChunkedStringBuffer();
		using (SPXmlTextWriter sPXmlTextWriter = new SPXmlTextWriter(buf))
		{
			GetPropertiesXml(sPXmlTextWriter, bLocalizeUsingWebUICulture);
			sPXmlTextWriter.Flush();
		}
		using SPXmlTextReader sPXmlTextReader = new SPXmlTextReader(buf);
		sPXmlTextReader.WhitespaceHandling = WhitespaceHandling.Significant;
		SPWeb web = Lists.Web;
		SPContext context = SPContext.GetContext(web);
		if (sPXmlTextReader.Read() && sPXmlTextReader.NodeType == XmlNodeType.Element && sPXmlTextReader.IsStartElement())
		{
			writer.WriteStartElement(sPXmlTextReader.Name);
			writer.WriteAttributes(sPXmlTextReader, defattr: true);
			WriteValidationPropertiesXml(writer);
			if (bLocalizeUsingWebUICulture)
			{
				Fields.GetSchemaXml(writer);
			}
			else
			{
				Fields.GetSchemaXmlInCurrentUICulture(writer);
			}
			if (HasExternalDataSource)
			{
				writer.WriteRaw(DataSource.ToXml());
			}
			writer.WriteStartElement("RegionalSettings");
			writer.WriteElementString("Language", web.Language.ToString(CultureInfo.InvariantCulture));
			writer.WriteElementString("Locale", context.RegionalSettings.LocaleId.ToString(CultureInfo.InvariantCulture));
			writer.WriteElementString("AdvanceHijri", context.RegionalSettings.AdjustHijriDays.ToString(CultureInfo.InvariantCulture));
			writer.WriteElementString("CalendarType", context.RegionalSettings.CalendarType.ToString(CultureInfo.InvariantCulture));
			writer.WriteElementString("Time24", context.RegionalSettings.Time24.ToString(CultureInfo.InvariantCulture));
			writer.WriteElementString("TimeZone", context.RegionalSettings.TimeZone.Information.Bias.ToString(CultureInfo.InvariantCulture));
			writer.WriteElementString("SortOrder", context.RegionalSettings.CollationLCID.ToString(CultureInfo.InvariantCulture));
			writer.WriteElementString("Presence", web.EffectivePresenceEnabled.ToString(CultureInfo.InvariantCulture));
			writer.WriteEndElement();
			writer.WriteStartElement("ServerSettings");
			writer.WriteElementString("ServerVersion", Microsoft.SharePoint.Upgrade.SPUtility.CurrentBuildVersion.ToString());
			writer.WriteElementString("RecycleBinEnabled", (!HasExternalDataSource && web.Site.WebApplication.RecycleBinEnabled).ToString(CultureInfo.InvariantCulture));
			writer.WriteElementString("ServerRelativeUrl", web.ServerRelativeUrl);
			writer.WriteEndElement();
			writer.WriteEndElement();
		}
	}

	/// <summary>Returns a Boolean value that specifies whether the specified list template and Web site support receiving e-mail.</summary>
	/// <returns>true if the list template and Web site support receiving e-mail; otherwise, false.</returns>
	/// <param name="templateType">An <see cref="T:Microsoft.SharePoint.SPListTemplateType" /> object that represents a template type.        </param>
	/// <param name="web">An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents a Web site.</param>
	public static bool ServerTemplateCanReceiveEmail(SPListTemplateType templateType, SPWeb web)
	{
		if (web != null && SPMeeting.IsMeetingWorkspaceWeb(web))
		{
			return false;
		}
		if (SPEmailHandler.HasHandler(templateType))
		{
			return true;
		}
		SPElementProvider sPElementProvider = new SPElementProvider();
		List<SPEventElement> list = sPElementProvider.QueryForEventReceivers(web, templateType);
		foreach (SPEventElement item in list)
		{
			SPEventReceiverDefinitionCollection sPEventReceiverDefinitionCollection = new SPEventReceiverDefinitionCollection(web, item);
			foreach (SPEventReceiverDefinition item2 in sPEventReceiverDefinitionCollection)
			{
				if (item2.Type == SPEventReceiverType.EmailReceived)
				{
					return true;
				}
			}
		}
		return false;
	}

	/// <returns>Returns <see cref="T:System.Data.DataTable" />.</returns>
	/// <param name="query"></param>
	/// <param name="flags"></param>
	/// <param name="position"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ShimmedTypeOutParam)]
	public DataTable GetDataTable(SPQuery query, SPListGetDataTableOptions flags, out SPListItemCollectionPosition position)
	{
		if (query == null)
		{
			throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentNullException("query");
		}
		SPListItemCollection itemsForDataTable = GetItemsForDataTable(query, flags);
		DataTable dataTable = itemsForDataTable.GetDataTable();
		position = itemsForDataTable.ListItemCollectionPosition;
		return dataTable;
	}

	/// <param name="query"></param>
	/// <param name="flags"></param>
	/// <param name="dataTable"></param>
	/// <param name="position"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ShimmedTypeOutParam)]
	public void AppendDataTable(SPQuery query, SPListGetDataTableOptions flags, DataTable dataTable, out SPListItemCollectionPosition position)
	{
		if (query == null)
		{
			throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentNullException("query");
		}
		if (dataTable == null)
		{
			throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentNullException("dataTable");
		}
		SPListItemCollection itemsForDataTable = GetItemsForDataTable(query, flags);
		itemsForDataTable.AppendDataTable(dataTable);
		position = itemsForDataTable.ListItemCollectionPosition;
	}

	internal void SetWorkflowsAssociated(bool bWorkflowsAssociated)
	{
		if (bWorkflowsAssociated)
		{
			Flags |= 67108864uL;
		}
		else
		{
			Flags &= 4227858431uL;
		}
		m_ListAttributesDict["WorkflowsAssociated"] = bWorkflowsAssociated;
	}

	internal void SetListNoThrottle(bool nothrottlevalue)
	{
		SPSite site = ParentWeb.Site;
		if (!site.WebApplication.Farm.CurrentUserIsAdministrator(allowContentApplicationAccess: true))
		{
			SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
			return;
		}
		SqlSession sqlSession = site.SqlSession;
		using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_MakeExceptionForThrottle(site.ID, ParentWeb.ID, ID, nothrottlevalue))
		{
			sqlSession.ExecuteNonQuery(sPSqlCommand);
		}
		DirtyProps();
	}

	private static bool IsZeroRoundTripDisabledOnFarm()
	{
		bool flag = false;
		SPFarm local = SPFarm.Local;
		if (local == null)
		{
			ULS.SendTraceTag(2887832u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Local farm does not exist.  Therefore, treating as if 0RT is enabled on the farm.");
		}
		else
		{
			object obj = local.Properties["DisableOpenFileAsync"];
			if (obj == null)
			{
				ULS.SendTraceTag(2887833u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Local farm does not have a '{0}' property.  Therefore, 0RT is enabled on the farm.", "DisableOpenFileAsync");
			}
			else
			{
				bool? flag2 = obj as bool?;
				if (!flag2.HasValue)
				{
					ULS.SendTraceTag(2887834u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "'{0}' property on local farm is not boolean (actual type:{1}).  Therefore, 0RT is enabled on the farm.", "DisableOpenFileAsync", obj.GetType().Name);
				}
				else
				{
					flag = flag2.Value;
					ULS.SendTraceTag(2887835u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Value of '{0}' property on local farm is {1}.", "DisableOpenFileAsync", flag);
				}
			}
		}
		return flag;
	}

	internal void SetRequestAccessOnImport(bool value)
	{
		SPWeb parentWeb = ParentWeb;
		SPSecurity.SetListInHttpContext(HttpContext.Current, InternalName);
		parentWeb.Request.SetRequestAccessInfo(parentWeb.Url, InternalName, 1u, value, null);
		if (value)
		{
			Flags &= 4294966783uL;
		}
		else
		{
			Flags |= 512uL;
		}
	}

	internal override SPReusableAcl GetReusableAcl(bool requirePermissionCheck, bool useCache)
	{
		if (useCache && !requirePermissionCheck)
		{
			if (m_acl == null)
			{
				m_acl = new SPReusableAcl(m_Lists.Web.Request, m_Lists.Web.DefaultUrl, SecurableObjectImpl.ScopeId, requirePermissionCheck);
			}
			return m_acl;
		}
		return new SPReusableAcl(m_Lists.Web.Request, m_Lists.Web.DefaultUrl, SecurableObjectImpl.ScopeId, requirePermissionCheck);
	}

	/// <summary>Returns the title of the list.</summary>
	/// <returns>A string that contains the title.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		return Title;
	}

	/// <summary>Returns a collection of items from the list based on the specified query.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItemCollection" /> object that represents the items.</returns>
	/// <param name="query">An <see cref="T:Microsoft.SharePoint.SPQuery" /> object that contains the query.</param>
	[ClientCallable]
	public SPListItemCollection GetItems([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPQuery query)
	{
		SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.Query.Items.Get");
		LogByTemplate(ListUsageKind.ItemsGet);
		if (query != null)
		{
			query.LogFeatureUse("Content Management.Content.Lists.Query.", ".Items.Get");
			if (SPRequestModule.IsCsomRestRequest(HttpContext.Current) && !query.m_bExpandUserFieldState.HasValue)
			{
				query.ExpandUserField = true;
			}
		}
		SPListItemCollection result = new SPListItemCollection(this, query);
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UserEngagementLogging))
		{
			using (new SPMonitoredScope("UserEngagementLogging:GetItemsUserEvent", 5u, new SPSqlQueryCounter(0)))
			{
				LogGetItemsEngagementEvents();
			}
		}
		return result;
	}

	[ClientCallableMethod(Name = "GetItemById", CacheReturnValue = true, OperationType = OperationType.Read, ClientLibraryTargets = (ClientLibraryTargets.DotNetFramework | ClientLibraryTargets.Silverlight | ClientLibraryTargets.RESTful))]
	internal SPListItem GetItemById_Client(int id)
	{
		return GetItemById_Client(id, bDatesInUtc: true);
	}

	internal SPListItem GetItemById_Client(int id, bool bDatesInUtc)
	{
		return GetItemById(id.ToString(CultureInfo.InvariantCulture), id, null, cacheRowsetAndId: false, null, bDatesInUtc);
	}

	[ClientCallableExceptionConstraint(FixedId = "invalidformat", Condition = "sId is not a list item identifier, and the list is not an external list.", ErrorType = typeof(FormatException))]
	[ClientCallableExceptionConstraint(FixedId = "listitemnotfound", ErrorCode = -2130575338, Condition = "List item does not exist, and the list is an external list.", ErrorType = typeof(SPException))]
	[ClientCallableMethod(Name = "GetItemByStringId", CacheReturnValue = true, OperationType = OperationType.Read, Internal = true)]
	internal SPListItem GetItemByStringId_Client([ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)][ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string sId)
	{
		if (HasExternalDataSource)
		{
			SPListDataSource dataSource = DataSource;
			SPQuery trivialQueryExternalListUtc = SPQuery.TrivialQueryExternalListUtc;
			SPListItemCollection items = GetItems(trivialQueryExternalListUtc);
			return dataSource.GetListItemByBdcIdentity(items, sId);
		}
		int id = Convert.ToInt32(sId, CultureInfo.InvariantCulture);
		return GetItemById_Client(id);
	}

	/// <summary>Returns a collection of list items from the list based on the specified view.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItemCollection" /> object that represents the list items.</returns>
	/// <param name="view">An <see cref="T:Microsoft.SharePoint.SPView" /> object that represents the view.</param>
	public SPListItemCollection GetItems(SPView view)
	{
		if (view == null)
		{
			throw new ArgumentNullException("view");
		}
		SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.View.Items.Get");
		LogByTemplate(ListUsageKind.ItemsGet);
		SPListItemCollection sPListItemCollection = null;
		return new SPListItemCollection(this, new SPQuery(), view.InternalName);
	}

	/// <summary>Returns a collection of list items from the list based on the specified query and view.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItemCollection" /> object that represents the list items.</returns>
	/// <param name="query">An <see cref="T:Microsoft.SharePoint.SPQuery" /> object that specifies the query.</param>
	/// <param name="viewName">A string that contains the GUID that specifies the view that is enclosed in braces ({}) and that is all uppercase. This value can be generated using View.ID.ToString("B").ToUpper().</param>
	public SPListItemCollection GetItems(SPQuery query, string viewName)
	{
		SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.View.Query.Items.Get");
		LogByTemplate(ListUsageKind.ItemsGet);
		query?.LogFeatureUse("Content Management.Content.Lists.View.Query.", ".Items.Get");
		SPListItemCollection sPListItemCollection = null;
		return new SPListItemCollection(this, query, viewName);
	}

	/// <summary>Returns the list item with the specified integer ID.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItem" /> object that represents the item.</returns>
	/// <param name="id">A 32-bit integer that identifies the item. The value of this parameter does not correspond to the index of the item within the collection of items for the list, but to the value of the <see cref="P:Microsoft.SharePoint.SPListItem.ID" /> property of the <see cref="T:Microsoft.SharePoint.SPListItem.SPListItem" /> class.</param>
	public SPListItem GetItemById(int id)
	{
		return GetItemById(id, null, cacheRowsetAndId: false, null);
	}

	public SPListItem GetItemByIdSelectedFields(int id, params string[] fields)
	{
		if (fields == null)
		{
			throw new ArgumentNullException("fields");
		}
		StringBuilder stringBuilder = new StringBuilder();
		foreach (string text in fields)
		{
			if (text != null)
			{
				stringBuilder.Append("<FieldRef Name=\"" + text + "\"/>");
			}
		}
		foreach (SPField field in Fields)
		{
			bool flag = false;
			foreach (string text2 in fields)
			{
				if (text2 == field.InternalName)
				{
					flag = true;
					break;
				}
			}
			if (!flag && field.MustFetchByDefault)
			{
				stringBuilder.Append("<FieldRef Name=\"");
				stringBuilder.Append(field.InternalName);
				stringBuilder.Append("\"/>");
			}
		}
		return GetItemById(id, null, cacheRowsetAndId: false, stringBuilder.ToString());
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPListItem" />.</returns>
	/// <param name="id"></param>
	public SPListItem GetItemByIdAllFields(int id)
	{
		return GetItemById(id, null, cacheRowsetAndId: false, null);
	}

	internal SPListItem GetItemById(int id, bool cacheRowsetAndId)
	{
		return GetItemById(id, null, cacheRowsetAndId, null);
	}

	internal SPListItem GetItemById(int id, string strRootFolder, bool cacheRowsetAndId, string strViewFields)
	{
		return GetItemById(id.ToString(CultureInfo.InvariantCulture), id, strRootFolder, cacheRowsetAndId, strViewFields);
	}

	internal SPListItem GetItemById(string strId, int id, string strRootFolder, bool cacheRowsetAndId, string strViewFields)
	{
		return GetItemById(strId, id, strRootFolder, cacheRowsetAndId, strViewFields, bDatesInUtc: false);
	}

	internal SPListItem GetItemById(string strId, int id, string strRootFolder, bool cacheRowsetAndId, string strViewFields, bool bDatesInUtc)
	{
		return GetItemById(strId, id, strRootFolder, cacheRowsetAndId, strViewFields, bDatesInUtc, null);
	}

	internal SPListItem GetItemById(string strId, int id, string strRootFolder, bool cacheRowsetAndId, string strViewFields, bool bDatesInUtc, bool? bExpandQuery)
	{
		SPQuery sPQuery = new SPQuery();
		if (id < 0)
		{
			sPQuery.Query = "<Where><Eq><FieldRef Name=\"BdcIdentity\"></FieldRef><Value>" + strId + "</Value></Eq></Where>";
		}
		else
		{
			sPQuery.Query = "<Where><Eq><FieldRef Name=\"ID\"></FieldRef><Value Type=\"Integer\">" + strId + "</Value></Eq></Where>";
		}
		if (id >= 0)
		{
			sPQuery.SingleItemId = id;
		}
		sPQuery.QueryOpt = SPQuery.SPQueryOpt.ItemId;
		string text;
		if (string.IsNullOrEmpty(strRootFolder) || strRootFolder == "*")
		{
			text = "Scope=\"RecursiveAll\" ";
		}
		else
		{
			text = string.Empty;
			sPQuery.Folder = new SPFolder(ParentWeb, strRootFolder, bServerRel: true);
		}
		sPQuery.ViewAttributes = text + "ModerationType=\"Moderator\"";
		sPQuery.MeetingInstanceId = -2;
		sPQuery.CacheRowsetAndId = cacheRowsetAndId;
		if (!bExpandQuery.HasValue)
		{
			if (SPRequestModule.IsCsomRestRequest(HttpContext.Current))
			{
				sPQuery.ExpandUserField = true;
			}
			else
			{
				sPQuery.ExpandUserField = false;
			}
		}
		else
		{
			sPQuery.ExpandUserField = bExpandQuery.Value;
		}
		sPQuery.ViewFields = strViewFields;
		sPQuery.DatesInUtc = bDatesInUtc;
		sPQuery.RowLimit = 1u;
		SPListItemCollection items = GetItems(sPQuery);
		if ((!SPContext.RenderingFromCurrentMetainfo || !SPContext.GettingItemFromCurrentContextItem) && items.Count == 0)
		{
			if (IsUserInformationList)
			{
				throw new ArgumentException(SPResource.GetString("CannotFindUser"));
			}
			throw new ArgumentException(SPResource.GetString("ItemGone"));
		}
		return items[0];
	}

	internal SPListItemCollection GetItemsByManyIds(List<int> itemIds, uint limit, bool cacheRowsetAndId)
	{
		string format = "<Value Type='Counter'>{0}</Value>";
		StringBuilder stringBuilder = new StringBuilder();
		foreach (int itemId in itemIds)
		{
			stringBuilder.AppendFormat(CultureInfo.InvariantCulture, format, new object[1] { itemId });
		}
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = "<Where><In><FieldRef Name='ID' /><Values>" + stringBuilder.ToString() + "</Values></In></Where>";
		sPQuery.QueryOpt = SPQuery.SPQueryOpt.ManyItemIds;
		sPQuery.RowLimit = limit;
		sPQuery.MeetingInstanceId = -2;
		sPQuery.CacheRowsetAndId = cacheRowsetAndId;
		return GetItems(sPQuery);
	}

	internal SPListItemCollection GetItemsByTitle(string title, uint limit)
	{
		return GetItemsByTitle(title, limit, null, cacheRowsetAndId: false);
	}

	internal SPListItemCollection GetItemsByTitle(string title, uint limit, string strRootFolder, bool cacheRowsetAndId)
	{
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = "<Where><Eq><FieldRef Name=\"Title\"></FieldRef><Value Type=\"Text\">" + SPHttpUtility.XmlValueEncode(title) + "</Value></Eq></Where>";
		sPQuery.RowLimit = limit;
		string text;
		if (string.IsNullOrEmpty(strRootFolder) || strRootFolder == "*")
		{
			text = "Scope=\"RecursiveAll\" ";
		}
		else
		{
			text = string.Empty;
			sPQuery.Folder = new SPFolder(ParentWeb, strRootFolder, bServerRel: true);
		}
		sPQuery.ViewAttributes = text + "ModerationType=\"Moderator\"";
		sPQuery.MeetingInstanceId = -2;
		sPQuery.CacheRowsetAndId = cacheRowsetAndId;
		return GetItems(sPQuery);
	}

	/// <summary>Returns the list item that is associated with the specified global unique identifier (GUID).  </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItem" /> object that represents the item.</returns>
	/// <param name="uniqueId">The global unique identifier (GUID) that is associated with the list item.</param>
	public SPListItem GetItemByUniqueId(Guid uniqueId)
	{
		return GetItemByUniqueId(uniqueId, null, bDatesInUtc: false);
	}

	internal SPListItem GetItemByUniqueId(Guid uniqueId, string strViewFields)
	{
		return GetItemByUniqueId(uniqueId, strViewFields, bDatesInUtc: false);
	}

	internal SPListItem GetItemByUniqueId(Guid uniqueId, string strViewFields, bool bDatesInUtc)
	{
		return GetItemByUniqueId(uniqueId, strViewFields, bDatesInUtc, bExpandQuery: false);
	}

	internal SPListItem GetItemByUniqueId(Guid uniqueId, string strViewFields, bool bDatesInUtc, bool bExpandQuery)
	{
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = "<Where><Eq><FieldRef Name=\"UniqueId\"></FieldRef><Value Type=\"Guid\">" + uniqueId.ToString("B") + "</Value></Eq></Where>";
		sPQuery.ViewAttributes = "Scope=\"RecursiveAll\" ModerationType=\"Moderator\"";
		sPQuery.ViewFields = strViewFields;
		sPQuery.MeetingInstanceId = -2;
		sPQuery.QueryOpt = SPQuery.SPQueryOpt.UniqueId;
		sPQuery.RowLimit = 1u;
		sPQuery.DatesInUtc = bDatesInUtc;
		SPListItemCollection items = GetItems(sPQuery);
		if (items.Count == 0)
		{
			if (IsUserInformationList)
			{
				throw new ArgumentException(SPResource.GetString("CannotFindUser"));
			}
			throw new ArgumentException();
		}
		return items[0];
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPRelatedFieldCollection" />.</returns>
	[ClientCallableMethod(OperationType = OperationType.Read)]
	public SPRelatedFieldCollection GetRelatedFields()
	{
		return GetRelatedFieldsCore(null);
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPRelatedFieldCollection" />.</returns>
	/// <param name="deleteBehavior"></param>
	public SPRelatedFieldCollection GetRelatedFields(SPRelationshipDeleteBehavior deleteBehavior)
	{
		return GetRelatedFieldsCore(deleteBehavior);
	}

	internal SPRelatedFieldCollection GetRelatedFieldsCore(SPRelationshipDeleteBehavior? deleteBehavior)
	{
		return new SPRelatedFieldCollection(this, deleteBehavior);
	}

	[ClientCallableMethod(Name = "GetRelatedFieldsExtendedData", ClientLibraryTargets = ClientLibraryTargets.JavaScript)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	internal SPRelatedFieldExtendedDataCollection GetRelatedFieldsExtendedData_Client()
	{
		List<SPRelatedFieldExtendedData> list = new List<SPRelatedFieldExtendedData>();
		SPRelatedFieldCollection relatedFieldsCore = GetRelatedFieldsCore(null);
		if (relatedFieldsCore.Count > 0)
		{
			Microsoft.SharePoint.Utilities.SPUtility.BuildExtendedRelatedFieldsData(ParentWeb, list, relatedFieldsCore, bNeverAppendFieldTitle: false);
		}
		list.Sort(SPRelatedFieldExtendedData.ComparerInstance);
		return new SPRelatedFieldExtendedDataCollection(list);
	}

	/// <summary>Returns the content type identifier for the content type with the specified URL.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPContentTypeId" /> value that represents the content type identifier.</returns>
	/// <param name="url">A string that contains the URL for the content type.  </param>
	public SPContentTypeId GetContentTypeIdByUrl(string url)
	{
		if (string.IsNullOrEmpty(url))
		{
			return SPBuiltInContentTypeId.RootOfList;
		}
		SPWeb web = Lists.Web;
		url = web.GetServerRelativeUrlFromUrl(url);
		if (url.Equals(web.GetServerRelativeUrlFromUrl(RootFolderUrl), StringComparison.OrdinalIgnoreCase))
		{
			return SPBuiltInContentTypeId.RootOfList;
		}
		web.Request.GetFolderContentTypeId(web.Url, url, out var pvarContentTypeId);
		if (pvarContentTypeId == null)
		{
			return SPBuiltInContentTypeId.RootOfList;
		}
		return new SPContentTypeId((byte[])pvarContentTypeId);
	}

	internal static void SetServerVariables(SPWeb web, string url, string QueryString)
	{
		if (url == null || QueryString == null || !(QueryString != string.Empty))
		{
			return;
		}
		string text = QueryString;
		int num = 0;
		int num2 = 0;
		text = QueryString;
		while (num2 != -1)
		{
			num = text.IndexOf('=');
			num2 = text.IndexOf('&');
			if (num2 == 0)
			{
				text = text.Substring(num2 + 1);
				continue;
			}
			if ((num > num2 && num2 != -1) || num == num2)
			{
				web.Request.SetVar(url, HttpUtility.UrlDecode(text), "");
				text = text.Substring(num + 1);
				continue;
			}
			if (num2 == -1)
			{
				web.Request.SetVar(url, HttpUtility.UrlDecode(text.Substring(0, num)), HttpUtility.UrlDecode(text.Substring(num + 1)));
				continue;
			}
			if (num > 0)
			{
				web.Request.SetVar(url, HttpUtility.UrlDecode(text.Substring(0, num)), HttpUtility.UrlDecode(text.Substring(num + 1, num2 - (num + 1))));
			}
			text = text.Substring(num2 + 1);
		}
	}

	internal static void SetServerVariables(SPWeb web, string url, string QueryString, int filterFieldIndex)
	{
		if (url == null && string.IsNullOrEmpty(QueryString))
		{
			return;
		}
		Regex regex = new Regex("(?<key>(((?<base>Filter((Field)|(Value)))(?<index>[0-9]+))|([^=&]+)))(=(?<value>[^&]*))?&?", RegexOptions.ExplicitCapture | RegexOptions.CultureInvariant);
		MatchCollection matchCollection = regex.Matches(QueryString);
		int num = int.MaxValue;
		foreach (Match item in matchCollection)
		{
			num = Math.Min(num, int.Parse(item.Groups["index"].Value, CultureInfo.InvariantCulture));
		}
		int num2 = filterFieldIndex - num + 1;
		foreach (Match item2 in matchCollection)
		{
			string text = item2.Groups["key"].Value;
			if (string.IsNullOrEmpty(text))
			{
				continue;
			}
			string value = item2.Groups["base"].Value;
			if (!string.IsNullOrEmpty(value))
			{
				int result = 0;
				if (int.TryParse(item2.Groups["index"].Value, out result))
				{
					text = value + (result + num2).ToString(CultureInfo.InvariantCulture);
				}
			}
			web.Request.SetVar(url, HttpUtility.UrlDecode(text), HttpUtility.UrlDecode(item2.Groups["value"].Value));
		}
	}

	internal bool SubsumedByListRootFolder(string strUrl)
	{
		bool result = false;
		if (!string.IsNullOrEmpty(strUrl))
		{
			string serverRelativeUrl = RootFolder.ServerRelativeUrl;
			if (Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(strUrl, serverRelativeUrl) || Microsoft.SharePoint.Utilities.SPUtility.StsStartsWith(strUrl, serverRelativeUrl + "/"))
			{
				result = true;
			}
		}
		return result;
	}

	internal void SetViewRenderParametersFromUrl(SPWeb web, string currentUrl, NameValueCollection coll, HttpContext context, ref string instanceID, ref string selectedID, ref string filterString, ref string rootFolder, ref string folderCtId, ref string paged, ref string pagedPrev, ref StringBuilder pagingTokens)
	{
		StringBuilder stringBuilder = new StringBuilder();
		string[] allKeys = coll.AllKeys;
		folderCtId = null;
		rootFolder = null;
		for (int i = 0; i < allKeys.Length; i++)
		{
			if (string.IsNullOrEmpty(allKeys[i]))
			{
				continue;
			}
			string[] values = coll.GetValues(allKeys[i]);
			if (allKeys[i] == "SelectedID")
			{
				selectedID = values[0];
			}
			else if (allKeys[i] == "RootFolder")
			{
				rootFolder = ValidateRootFolder(values[0], web, this);
			}
			else if (allKeys[i] == "FolderCTID")
			{
				folderCtId = values[0];
				if (string.IsNullOrEmpty(folderCtId))
				{
					continue;
				}
			}
			else if (allKeys[i] == "Paged")
			{
				paged = values[0];
			}
			else if (allKeys[i] == "PagedPrev")
			{
				pagedPrev = values[0];
			}
			else if (allKeys[i].StartsWith("p_") || allKeys[i] == "PageFirstRow" || allKeys[i] == "PageLastRow")
			{
				if (pagingTokens == null)
				{
					pagingTokens = new StringBuilder();
				}
				pagingTokens.Append(allKeys[i]);
				pagingTokens.Append("=");
				pagingTokens.Append(values[0]);
				pagingTokens.Append("&");
			}
			else if (allKeys[i] == "InstanceID")
			{
				instanceID = values[0];
			}
			else if ((allKeys[i].StartsWith("Filter") || allKeys[i].StartsWith("Sort")) && allKeys[i] != "Filter")
			{
				stringBuilder.Append(allKeys[i]);
				stringBuilder.Append("=");
				stringBuilder.Append(values[0]);
				stringBuilder.Append("&");
			}
			web.Request.SetVar(currentUrl, allKeys[i], values[0]);
		}
		filterString = stringBuilder.ToString();
		if (string.IsNullOrEmpty(rootFolder))
		{
			string value = SPRequestParameterUtility.GetValue<string>(context.Request, "InplRootFolder", SPRequestParameterSource.Form);
			if (value != null)
			{
				rootFolder = ValidateRootFolder(value, web, this);
			}
		}
	}

	internal void SetViewRenderQueryParameters(HttpContext context, string currentUrl, SPWeb web, string listName, string viewGuid, SPView designerView, bool gridView)
	{
		string instanceID = null;
		string selectedID = null;
		string filterString = null;
		string rootFolder = null;
		string folderCtId = null;
		string paged = null;
		string pagedPrev = null;
		StringBuilder pagingTokens = null;
		int lastFilterIndex = 0;
		SetViewRenderQueryParameters(context, currentUrl, web, listName, viewGuid, designerView, gridView, ref instanceID, ref selectedID, ref filterString, ref rootFolder, ref folderCtId, ref paged, ref pagedPrev, ref pagingTokens, ref lastFilterIndex);
	}

	internal void SetViewRenderQueryParameters(HttpContext context, string currentUrl, SPWeb web, string listName, string viewGuid, SPView designerView, bool gridview, ref string instanceID, ref string selectedID, ref string filterString, ref string rootFolder, ref string folderCtId, ref string paged, ref string pagedPrev, ref StringBuilder pagingTokens, ref int lastFilterIndex)
	{
		SPViewContext sPViewContext = null;
		if (!string.IsNullOrEmpty(viewGuid) && !string.IsNullOrEmpty(listName))
		{
			try
			{
				sPViewContext = SPContext.GetContext(context, new Guid(viewGuid), new Guid(listName), web).ViewContext;
			}
			catch (Exception)
			{
			}
		}
		if (sPViewContext == null)
		{
			sPViewContext = SPContext.Current.ViewContext;
		}
		if (gridview && viewGuid != null)
		{
			bool flag = false;
			if (this != null)
			{
				SPView sPView = null;
				sPView = ((designerView == null) ? GetView(viewGuid) : designerView);
				if (sPView != null)
				{
					string moderationType = sPView.ModerationType;
					flag = EnableModeration && (moderationType == null || moderationType.Length == 0);
				}
			}
			web.Request.SetVar(currentUrl, "GridView", "1");
			if (flag)
			{
				web.Request.SetVar(currentUrl, "ModListAllItemsView", "1");
			}
		}
		NameValueCollection queryString = context.Request.QueryString;
		string[] values = queryString.GetValues("View");
		string[] allKeys = queryString.AllKeys;
		string text = null;
		if (values != null && viewGuid != null && (values[0] == viewGuid || HttpUtility.UrlDecode(values[0]) == viewGuid))
		{
			SetViewRenderParametersFromUrl(web, currentUrl, queryString, context, ref instanceID, ref selectedID, ref filterString, ref rootFolder, ref folderCtId, ref paged, ref pagedPrev, ref pagingTokens);
			if (string.IsNullOrEmpty(sPViewContext.RootFolder))
			{
				sPViewContext.RootFolder = rootFolder;
			}
			if (string.IsNullOrEmpty(folderCtId) && ContentTypesEnabled)
			{
				folderCtId = sPViewContext.FolderContentTypeId.ToString();
				web.Request.SetVar(currentUrl, "FolderCTID", folderCtId);
			}
		}
		else
		{
			if (!gridview)
			{
				StringBuilder stringBuilder = new StringBuilder();
				if (filterString != null && filterString.Length > 0)
				{
					int num = filterString.LastIndexOf("FilterField");
					if (num >= 0)
					{
						int num2 = filterString.Substring(num).IndexOf('=');
						text = ((num2 <= 0) ? filterString.Substring(num) : filterString.Substring(num, num2));
					}
					stringBuilder.Append(filterString);
					stringBuilder.Append("&");
				}
				if (selectedID != null && selectedID.Length > 0)
				{
					stringBuilder.Append("SelectedID=");
					stringBuilder.Append(selectedID);
					stringBuilder.Append("&");
				}
				if (rootFolder != null && rootFolder.Length > 0)
				{
					stringBuilder.Append("RootFolder");
					stringBuilder.Append("=");
					stringBuilder.Append(rootFolder);
					stringBuilder.Append("&");
				}
				if (folderCtId != null && folderCtId.Length > 0)
				{
					stringBuilder.Append("FolderCTID");
					stringBuilder.Append("=");
					stringBuilder.Append(folderCtId);
					stringBuilder.Append("&");
				}
				SetServerVariables(web, currentUrl, stringBuilder.ToString());
			}
			if (values == null)
			{
				for (int i = 0; i < allKeys.Length; i++)
				{
					if (string.IsNullOrEmpty(allKeys[i]))
					{
						continue;
					}
					string[] values2 = queryString.GetValues(allKeys[i]);
					if (allKeys[i] == "RootFolder")
					{
						rootFolder = ValidateRootFolder(values2[0], web, this);
					}
					else if (allKeys[i] == "FolderCTID")
					{
						folderCtId = values2[0];
						if (string.IsNullOrEmpty(folderCtId))
						{
							continue;
						}
					}
					else if (allKeys[i] == "InstanceID")
					{
						instanceID = values2[0];
					}
					web.Request.SetVar(currentUrl, allKeys[i], values2[0]);
				}
				if (string.IsNullOrEmpty(sPViewContext.RootFolder))
				{
					sPViewContext.RootFolder = rootFolder;
				}
				if (string.IsNullOrEmpty(folderCtId) && ContentTypesEnabled)
				{
					folderCtId = sPViewContext.FolderContentTypeId.ToString();
					web.Request.SetVar(currentUrl, "FolderCTID", folderCtId);
				}
			}
			else
			{
				string[] values3 = queryString.GetValues("PageView");
				if (values3 != null && values3[0] != null)
				{
					web.Request.SetVar(currentUrl, "PageView", values3[0]);
				}
			}
		}
		if (text != null && !int.TryParse(text.Substring("FilterField".Length), out lastFilterIndex))
		{
			lastFilterIndex = 0;
		}
		if (values == null || values[0] == viewGuid || HttpUtility.UrlDecode(values[0]) == viewGuid)
		{
			string value = "CAML_";
			NameValueCollection form = context.Request.Form;
			string[] allKeys2 = form.AllKeys;
			for (int j = 0; j < allKeys2.Length; j++)
			{
				if (allKeys2[j] != null && allKeys2[j].StartsWith(value))
				{
					web.Request.SetVar(web.Url, allKeys2[j], form.GetValues(allKeys2[j])[0]);
				}
			}
		}
		if (!SPMeeting.IsMeetingWorkspaceWeb(web))
		{
			return;
		}
		web.MeetingInformation.InitInstanceInfo();
		if (string.IsNullOrEmpty(rootFolder))
		{
			rootFolder = web.MeetingInformation.GetListViewRootFolder(listName, null, instanceID);
		}
		if (rootFolder != null)
		{
			web.Request.SetVar(currentUrl, "RootFolder", rootFolder);
			if (HttpContext.Current != null)
			{
				HttpContext.Current.Items["mws-rootfolder-" + ID.ToString("D")] = rootFolder;
			}
		}
	}

	private string ValidateRootFolder(string strRootFolder, SPWeb web, SPList list)
	{
		string serverRelativeUrlFromUrl = web.GetServerRelativeUrlFromUrl(list.RootFolderUrl);
		string text = null;
		try
		{
			text = web.GetServerRelativeUrlFromUrl(strRootFolder);
		}
		catch (UriFormatException)
		{
			text = null;
		}
		if ((text != null && text == serverRelativeUrlFromUrl) || !list.SubsumedByListRootFolder(text))
		{
			strRootFolder = null;
		}
		return strRootFolder;
	}

	[ClientCallable]
	public string RenderListFormData([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] int itemId, [ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string formId, [ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] int mode)
	{
		if (itemId <= 0)
		{
			throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentUICulture, "RenderListFormInvalidItemId"));
		}
		if (mode < 1 || mode > 3)
		{
			throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentUICulture, "RenderListFormInvalidControlMode"));
		}
		SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.Items.Id.Int32.Form.Format");
		SPContext context = SPContext.GetContext(HttpContext.Current, itemId, ID, ParentWeb);
		context.FormContext.SetFormMode((SPControlMode)mode, forceSettingFormMlode: true);
		ClientFormManager clientFormManager = new ClientFormManager(context, formId);
		context.FormContext.ClientFormManager = clientFormManager;
		CSRListFieldIterator cSRListFieldIterator = new CSRListFieldIterator();
		cSRListFieldIterator.ControlMode = (SPControlMode)mode;
		cSRListFieldIterator.ItemContext = context;
		SPFieldCollection fields = context.Fields;
		foreach (SPField item in fields)
		{
			if (cSRListFieldIterator.FieldEnabledForClientForm(item))
			{
				clientFormManager.RegisterFormField(item, (SPControlMode)mode);
			}
		}
		if (mode != 3)
		{
			SPListItem listItem = context.ListItem;
			string[] array = new string[4] { "Author", "Editor", "Created", "Modified" };
			foreach (string strName in array)
			{
				SPField fieldByInternalName = listItem.Fields.GetFieldByInternalName(strName);
				if (fieldByInternalName != null)
				{
					clientFormManager.RegisterFormField(fieldByInternalName, SPControlMode.Display);
				}
			}
		}
		Dictionary<string, object> allFormData = clientFormManager.AllFormData;
		allFormData["JSLinks"] = clientFormManager.AllJSLinkFiles;
		JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
		return javaScriptSerializer.Serialize(allFormData);
	}

	[ClientCallable]
	public string RenderListData([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string viewXml)
	{
		SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.Query.Items.Json.Format");
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(viewXml)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		SPView sPView = new SPView(this, xmlDocument);
		sPView.JSLinkInternal = "clienttemplates.js";
		return RenderListData(viewXml, sPView);
	}

	private void WriteJSONKeyValuePair(TextWriter writer, string key)
	{
		writer.Write("\"{0}\":null,", key);
	}

	private void WriteJSONKeyValuePair(TextWriter writer, string key, long value)
	{
		writer.Write("\"{0}\":{1},", key, value);
	}

	private void WriteJSONKeyValuePair(TextWriter writer, string key, bool value, bool omitTrailingComma = false)
	{
		writer.Write("\"{0}\":{1}", key, value ? "true" : "false");
		if (!omitTrailingComma)
		{
			writer.Write(",");
		}
	}

	private void WriteJSONKeyValuePair(TextWriter writer, string key, string value, bool omitQuotes = false)
	{
		if (omitQuotes)
		{
			writer.Write("\"{0}\":{1},", key, value);
		}
		else
		{
			writer.Write("\"{0}\":\"{1}\",", key, SPHttpUtility.EcmaScriptStringLiteralEncode(value));
		}
	}

	private void RenderListContextInfo(TextWriter writer, SPView view, SPRenderListDataParameters parameters, bool writeListData, bool writeListSchema)
	{
		XsltListViewWebPart xsltListViewWebPart = null;
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPListPerfForOneDriveNext))
		{
			xsltListViewWebPart = InstantiateViewWithProperty(view, ParentWeb, parameters.ViewXml);
		}
		writer.Write("{");
		WriteJSONKeyValuePair(writer, "wpq", "");
		WriteJSONKeyValuePair(writer, "Templates", "{}", omitQuotes: true);
		writer.Write("\"ListData\":");
		XsltListViewWebPart xslWebPart = null;
		if (writeListData)
		{
			RenderListData(parameters.ViewXml, view, ecbMode: false, parameters, writer, out xslWebPart);
			if (xsltListViewWebPart == null)
			{
				xsltListViewWebPart = xslWebPart;
			}
		}
		else
		{
			writer.Write("null");
		}
		if (xsltListViewWebPart == null)
		{
			xsltListViewWebPart = InstantiateViewWithProperty(view, ParentWeb, parameters.ViewXml);
		}
		xsltListViewWebPart.RenderDataFromDataSource = true;
		xsltListViewWebPart.PrepareAndPerformTransform();
		writer.Write(",");
		writer.Write("\"ListSchema\":");
		if (writeListSchema)
		{
			RenderListSchema(xsltListViewWebPart, view, writer);
		}
		else
		{
			writer.Write("null");
		}
		writer.Write(",");
		WriteJSONKeyValuePair(writer, "BaseViewID", xsltListViewWebPart.IsMapView ? "MapView" : xsltListViewWebPart.View.BaseViewID);
		WriteJSONKeyValuePair(writer, "ListTemplateType", xsltListViewWebPart.TemplateType);
		WriteJSONKeyValuePair(writer, "listBaseType", (long)BaseType);
		WriteJSONKeyValuePair(writer, "noGroupCollapse", !xsltListViewWebPart.GroupCollapse);
		WriteJSONKeyValuePair(writer, "InlineEdit", xsltListViewWebPart.InlineEdit);
		if (!string.IsNullOrEmpty(view.OverrideSelectCommand))
		{
			WriteJSONKeyValuePair(writer, "overrideSelectCommand", view.OverrideSelectCommand);
		}
		if (!string.IsNullOrEmpty(xsltListViewWebPart.CurrentFilterOperationsQString))
		{
			WriteJSONKeyValuePair(writer, "overrideFilterQstring", xsltListViewWebPart.CurrentFilterOperationsQString);
		}
		if (!string.IsNullOrEmpty(xsltListViewWebPart.OverrideScope))
		{
			WriteJSONKeyValuePair(writer, "overrideScope", xsltListViewWebPart.OverrideScope);
		}
		WriteJSONKeyValuePair(writer, "NavigateForFormsPages", NavigateForFormsPages);
		WriteJSONKeyValuePair(writer, "BasePermissions", xsltListViewWebPart.BasePermissionsForContextInfo, omitQuotes: true);
		SPUser currentUser = xsltListViewWebPart.Web.CurrentUser;
		WriteJSONKeyValuePair(writer, "CurrentUserIsSiteAdmin", currentUser?.IsSiteAdmin ?? false);
		WriteJSONKeyValuePair(writer, "IsAppWeb", xsltListViewWebPart.Web.IsAppWeb);
		WriteJSONKeyValuePair(writer, "AllowGridMode", xsltListViewWebPart.AllowGridMode);
		WriteJSONKeyValuePair(writer, "inGridMode", xsltListViewWebPart.InGridMode);
		WriteJSONKeyValuePair(writer, "listTemplate", xsltListViewWebPart.TemplateType);
		WriteJSONKeyValuePair(writer, "listName", InternalName);
		WriteJSONKeyValuePair(writer, "rootFolder", xsltListViewWebPart.RootFolder);
		WriteJSONKeyValuePair(writer, "view", xsltListViewWebPart.ViewForContextInfo);
		WriteJSONKeyValuePair(writer, "viewTitle", xsltListViewWebPart.ViewTitleForContextInfo);
		WriteJSONKeyValuePair(writer, "listUrlDir", xsltListViewWebPart.ListUrlDirForContextInfo);
		WriteJSONKeyValuePair(writer, "HttpPath", xsltListViewWebPart.HttpPathForContextInfo);
		WriteJSONKeyValuePair(writer, "HttpRoot", xsltListViewWebPart.HttpRootForContextInfo);
		if (SPContext.Current != null && SPContext.Current.HasRemoteContext)
		{
			WriteJSONKeyValuePair(writer, "RealHttpRoot", xsltListViewWebPart.m_realWeb.Url);
		}
		bool value = SPContext.Current != null && SPContext.Current.Site != null && Microsoft.SharePoint.Utilities.SPUtility.IsNoScriptEnabled(SPContext.Current.Site);
		WriteJSONKeyValuePair(writer, "NoScriptEnabled", value);
		WriteJSONKeyValuePair(writer, "imagesPath", xsltListViewWebPart.ImagesPathForContextInfo);
		if (string.IsNullOrEmpty(xsltListViewWebPart.Web.PortalUrl))
		{
			WriteJSONKeyValuePair(writer, "PortalUrl");
		}
		else
		{
			WriteJSONKeyValuePair(writer, "PortalUrl", xsltListViewWebPart.Web.Site.PortalUrl);
		}
		WriteJSONKeyValuePair(writer, "SendToLocationName", SendToLocationName);
		WriteJSONKeyValuePair(writer, "SendToLocationUrl", SendToLocationUrl);
		WriteJSONKeyValuePair(writer, "RecycleBinEnabled", xsltListViewWebPart.Web.Site.WebApplication.RecycleBinEnabled ? 1 : 0);
		WriteJSONKeyValuePair(writer, "OfficialFileName", xsltListViewWebPart.Web.Site.WebApplication.OfficialFileName);
		WriteJSONKeyValuePair(writer, "OfficialFileNames", xsltListViewWebPart.OfficialFileNames);
		WriteJSONKeyValuePair(writer, "WriteSecurity", WriteSecurity.ToString(CultureInfo.InvariantCulture));
		WriteJSONKeyValuePair(writer, "SiteTitle", xsltListViewWebPart.Web.Title);
		WriteJSONKeyValuePair(writer, "ListTitle", Title);
		WriteJSONKeyValuePair(writer, "displayFormUrl", xsltListViewWebPart.FormUrls.DisplayFormUrl);
		WriteJSONKeyValuePair(writer, "newFormUrl", xsltListViewWebPart.FormUrls.NewFormUrl_Encoded);
		WriteJSONKeyValuePair(writer, "editFormUrl", xsltListViewWebPart.FormUrls.EditFormUrl);
		WriteJSONKeyValuePair(writer, "ctxId", xsltListViewWebPart.ViewCounter);
		WriteJSONKeyValuePair(writer, "isXslView", value: true);
		WriteJSONKeyValuePair(writer, "IsClientRendering", value: true);
		if (currentUser != null)
		{
			WriteJSONKeyValuePair(writer, "CurrentUserId", currentUser.ID);
		}
		else
		{
			WriteJSONKeyValuePair(writer, "CurrentUserId");
		}
		WriteJSONKeyValuePair(writer, "isModerated", EnableModeration);
		WriteJSONKeyValuePair(writer, "isForceCheckout", ForceCheckout);
		WriteJSONKeyValuePair(writer, "EnableMinorVersions", EnableMinorVersions);
		WriteJSONKeyValuePair(writer, "verEnabled", EnableVersioning);
		WriteJSONKeyValuePair(writer, "recursiveView", (xsltListViewWebPart.View.Flags & 0x1000) != 0);
		WriteJSONKeyValuePair(writer, "WorkflowsAssociated", WorkflowsAssociated);
		if (HasExternalDataSource)
		{
			WriteJSONKeyValuePair(writer, "ExternalDataList", value: true);
			SPListDataSource dataSource = DataSource;
			if (dataSource != null)
			{
				WriteJSONKeyValuePair(writer, "EntityName", dataSource.GetProperty("Entity"));
				WriteJSONKeyValuePair(writer, "EntityNamespace", dataSource.GetProperty("EntityNamespace"));
				WriteJSONKeyValuePair(writer, "SpecificFinderName", dataSource.GetProperty("SpecificFinder"));
				WriteJSONKeyValuePair(writer, "LobSystemInstanceName", dataSource.GetProperty("LobSystemInstance"));
			}
		}
		WriteJSONKeyValuePair(writer, "ContentTypesEnabled", ContentTypesEnabled);
		if (HasRelatedCascadeLists == true)
		{
			WriteJSONKeyValuePair(writer, "HasRelatedCascadeLists", 1L);
		}
		WriteJSONKeyValuePair(writer, "DocumentLibraryCalloutOfficeWebAppPreviewersDisabled", xsltListViewWebPart.Web.DocumentLibraryCalloutOfficeWebAppPreviewersDisabled);
		WriteJSONKeyValuePair(writer, "RegionalSettingsTimeZoneBias", xsltListViewWebPart.RegionalSettingsTimeZoneBias);
		WriteJSONKeyValuePair(writer, "NewWOPIDocumentEnabled", xsltListViewWebPart.NewWOPIDocumentEnabled);
		if (xsltListViewWebPart.NewWOPIDocumentEnabled && !string.IsNullOrEmpty(xsltListViewWebPart.NewWOPIDocumentUrl))
		{
			WriteJSONKeyValuePair(writer, "NewWOPIDocumentUrl", xsltListViewWebPart.NewWOPIDocumentUrl);
		}
		WriteJSONKeyValuePair(writer, "AllowCreateFolder", EnableFolderCreation);
		WriteJSONKeyValuePair(writer, "CanShareLinkForNewDocument", xsltListViewWebPart.CanShareLinkForNewDocument);
		WriteJSONKeyValuePair(writer, "SiteTemplateId", xsltListViewWebPart.Web.WebTemplateId);
		WriteJSONKeyValuePair(writer, "ExcludeFromOfflineClient", EffectiveExcludeFromOfflineClient, omitTrailingComma: true);
		writer.Write("}");
	}

	internal static void SetViewFlags(SPView view, HttpContext Context)
	{
		view.IsGroupRender = SPRequestParameterUtility.QueryStringEquals(Context.Request, "IsGroupRender", "TRUE", StringComparison.Ordinal);
		bool flag = SPRequestParameterUtility.QueryStringEquals(Context.Request, "HasOverrideSelectCommand", "TRUE", StringComparison.Ordinal);
		string value = SPRequestParameterUtility.GetValue<string>(Context.Request, "OverrideSelectCommand", SPRequestParameterSource.Form);
		if (flag && !string.IsNullOrEmpty(value))
		{
			view.OverrideSelectCommand = value;
		}
		string value2 = SPRequestParameterUtility.GetValue<string>(Context.Request, "OverrideScope");
		if (!string.IsNullOrEmpty(value2))
		{
			SPViewScope scope = SPView.ConvertStringToViewScope(value2);
			view.Scope = scope;
		}
	}

	private static NameValueCollection ConvertToNameValueCollection(object o)
	{
		NameValueCollection nameValueCollection = new NameValueCollection();
		PropertyDescriptorCollection properties = System.ComponentModel.TypeDescriptor.GetProperties(o);
		foreach (PropertyDescriptor item in properties)
		{
			string name = item.Name;
			string text = (string)item.GetValue(o);
			if (text != null)
			{
				nameValueCollection[name] = text;
			}
		}
		return nameValueCollection;
	}

	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	internal Stream RenderListDataAsStream([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPRenderListDataParameters parameters, [ClientCallableParameter(RESTfulParameterSource = RESTfulParameterSource.Path)] SPRenderListDataOverrideParameters overrideParameters)
	{
		bool allowUnsafeUpdates = ParentWeb.AllowUnsafeUpdates;
		try
		{
			ParentWeb.AllowUnsafeUpdates = true;
			return RenderListDataAsStreamInternal(parameters, overrideParameters);
		}
		finally
		{
			ParentWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
		}
	}

	private Stream RenderListDataAsStreamInternal(SPRenderListDataParameters parameters, SPRenderListDataOverrideParameters overrideParameters)
	{
		if (parameters == null && overrideParameters == null)
		{
			throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentNullException("parameters");
		}
		if (parameters == null)
		{
			parameters = new SPRenderListDataParameters();
		}
		SPView sPView = null;
		string text = parameters.ViewXml;
		if (HttpContext.Current != null && overrideParameters != null)
		{
			SPRequest request = ParentWeb.Request;
			string url = ParentWeb.Url;
			NameValueCollection nameValueCollection = ConvertToNameValueCollection(overrideParameters);
			string[] allKeys = nameValueCollection.AllKeys;
			for (int i = 0; i < allKeys.Length; i++)
			{
				if (!string.IsNullOrEmpty(allKeys[i]))
				{
					string[] values = nameValueCollection.GetValues(allKeys[i]);
					request.SetVar(url, allKeys[i], values[0]);
					if (allKeys[i] == "View")
					{
						sPView = Views[new Guid(values[0])];
						SetViewFlags(sPView, HttpContext.Current);
						text = sPView.ListViewXml;
					}
					else if (allKeys[i] == "Cmd" && values[0] == "EcbView")
					{
						parameters.RenderOptions = SPRenderListDataOptions.MenuView;
					}
				}
			}
		}
		if (string.IsNullOrWhiteSpace(text) && SPContext.Current != null && SPContext.Current.HasRemoteContext)
		{
			sPView = SPContext.Current.GetRemoteContext().ViewContext.View;
			if (sPView != null)
			{
				text = sPView.ListViewXml;
			}
		}
		if (parameters.RenderOptions == SPRenderListDataOptions.None)
		{
			parameters.RenderOptions = SPRenderListDataOptions.ListData;
		}
		bool flag = (parameters.RenderOptions & SPRenderListDataOptions.ContextInfo) == SPRenderListDataOptions.ContextInfo;
		bool flag2 = (parameters.RenderOptions & SPRenderListDataOptions.ListData) == SPRenderListDataOptions.ListData;
		bool flag3 = (parameters.RenderOptions & SPRenderListDataOptions.ListSchema) == SPRenderListDataOptions.ListSchema;
		bool flag4 = (parameters.RenderOptions & SPRenderListDataOptions.MenuView) == SPRenderListDataOptions.MenuView;
		if (flag2 && flag3 && !flag)
		{
			throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentException("parameters.RenderOptions");
		}
		if (parameters.FolderServerRelativeUrl != null && !parameters.FolderServerRelativeUrl.StartsWith("/", StringComparison.Ordinal))
		{
			throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentException("parameters.FolderServerRelativeUrl");
		}
		if (!string.IsNullOrWhiteSpace(parameters.Paging))
		{
			ULS.SendTraceTag(3541086u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Paging={0}", parameters.Paging);
		}
		if (string.IsNullOrWhiteSpace(text))
		{
			throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentNullException("parameters.ViewXml");
		}
		if (sPView == null)
		{
			XmlDocument xmlDocument = new XmlDocument();
			using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(text)))
			{
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlDocument.Load(xmlTextReader);
			}
			sPView = new SPView(this, xmlDocument);
			sPView.JSLinkInternal = "clienttemplates.js";
		}
		Microsoft.SharePoint.Client.ChunkStringBuilder chunkStringBuilder = new Microsoft.SharePoint.Client.ChunkStringBuilder();
		TextWriter textWriter = chunkStringBuilder.CreateTextWriter(CultureInfo.InvariantCulture);
		if (flag)
		{
			RenderListContextInfo(textWriter, sPView, parameters, flag2, flag3);
		}
		else if (flag2)
		{
			RenderListData(text, sPView, ecbMode: false, parameters, textWriter);
		}
		else if (flag3)
		{
			XsltListViewWebPart xsltListViewWebPart = InstantiateViewWithProperty(sPView, ParentWeb, parameters.ViewXml);
			xsltListViewWebPart.PrepareAndPerformTransform();
			RenderListSchema(xsltListViewWebPart, sPView, textWriter);
		}
		else if (flag4)
		{
			bool shouldGetCascadeDeleteWarningMessage = overrideParameters != null && overrideParameters.CascDelWarnMessage == "1";
			RenderEcbView(sPView, sPView.InternalName, IsXslView: true, shouldGetCascadeDeleteWarningMessage, textWriter);
		}
		if (RESTfulOperationContext.Current != null)
		{
			RESTfulOperationContext.Current.ResponseStreamContentType = "application/json; charset=utf-8";
		}
		textWriter.Close();
		return chunkStringBuilder.CreateUTF8ReadonlyStream();
	}

	private string GetMultiFilter(string queryStr, string filterFieldName, HttpRequest Request)
	{
		if (Request == null)
		{
			return string.Empty;
		}
		Dictionary<int, string> dictionary = new Dictionary<int, string>();
		Dictionary<int, FilterOperation> dictionary2 = new Dictionary<int, FilterOperation>();
		NameValueCollection queryString = Request.QueryString;
		string[] allKeys = queryString.AllKeys;
		foreach (string text in allKeys)
		{
			if (string.IsNullOrEmpty(text))
			{
				continue;
			}
			if (text.StartsWith(BaseXsltListWebPart.FILTERFIELDS, StringComparison.Ordinal))
			{
				int key = int.Parse(text.Substring(BaseXsltListWebPart.FILTERFIELDSLENGTH), CultureInfo.InvariantCulture);
				string text2 = queryString.GetValues(text)[0];
				if (!(text2 == filterFieldName))
				{
					if (!dictionary2.ContainsKey(key))
					{
						FilterOperation filterOperation = new FilterOperation();
						filterOperation.IsFromQueryString = true;
						filterOperation.OperationType = "In";
						filterOperation.IsMultipleFilter = true;
						dictionary2[key] = filterOperation;
					}
					dictionary[key] = text2;
				}
			}
			else if (text.StartsWith(BaseXsltListWebPart.FILTERVALUES, StringComparison.Ordinal))
			{
				int key2 = int.Parse(text.Substring(BaseXsltListWebPart.FILTERVALUESLENGTH), CultureInfo.InvariantCulture);
				if (!dictionary2.ContainsKey(key2))
				{
					FilterOperation filterOperation2 = new FilterOperation();
					filterOperation2.IsFromQueryString = true;
					filterOperation2.OperationType = "In";
					filterOperation2.IsMultipleFilter = true;
					dictionary2[key2] = filterOperation2;
				}
				dictionary2[key2].FilterValue = queryString.GetValues(text)[0];
			}
		}
		Dictionary<string, FilterOperation> dictionary3 = new Dictionary<string, FilterOperation>();
		foreach (int key3 in dictionary.Keys)
		{
			string text3 = dictionary[key3];
			if (!string.IsNullOrEmpty(text3))
			{
				dictionary3[text3] = dictionary2[key3];
			}
		}
		XmlElement xmlElement = SPDataSourceView.ModifyQueryForMultipleFilters(this, "<View>" + queryStr + "</View>", dictionary3);
		if (xmlElement != null)
		{
			queryStr = "<Query>" + xmlElement.FirstChild.InnerXml + "</Query>";
		}
		return queryStr;
	}

	internal string GetDistinctValues(bool bProcessQString, SPView view, string fieldName)
	{
		try
		{
			HttpContext current = HttpContext.Current;
			string text;
			if (bProcessQString && current != null)
			{
				string s = (string)current.Items["ProcessedViewXml"];
				XmlDocument xmlDocument = new XmlDocument();
				using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(s)))
				{
					xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
					xmlDocument.Load(xmlTextReader);
				}
				XmlNode xmlNode = xmlDocument.SelectSingleNode("/View/Query");
				text = xmlNode.InnerXml;
			}
			else
			{
				text = view.Query;
			}
			string empty = string.Empty;
			string text2 = "1";
			string text3 = string.Empty;
			DataFormDdwRuntime dataFormDdwRuntime = null;
			if (HasExternalDataSource)
			{
				string viewXml = view.GetViewXml();
				XsltListViewWebPart xsltListViewWebPart = InstantiateViewWithProperty(view, ParentWeb, viewXml);
				xsltListViewWebPart.ResolveQueryStringsToParameterValues();
				string selectCommand = xsltListViewWebPart.ApplyFilterToSelectCommand(viewXml);
				string filterQuery = DataFormWebPart.GetFilterQuery(xsltListViewWebPart, selectCommand);
				dataFormDdwRuntime = new DataFormDdwRuntime();
				dataFormDdwRuntime.Wp = xsltListViewWebPart;
				text2 = int.MaxValue.ToString(CultureInfo.InvariantCulture);
				text3 = view.Method;
				text = filterQuery + "<OrderBy><FieldRef Name=\"" + SPHttpUtility.HtmlEncode(fieldName) + "\"/></OrderBy>";
			}
			empty = empty + "<Query>" + text + "</Query>";
			if (!string.IsNullOrEmpty(view.ProjectedFields))
			{
				empty = empty + "<ProjectedFields>" + view.ProjectedFields + "</ProjectedFields>";
			}
			if (!string.IsNullOrEmpty(view.Joins))
			{
				empty = empty + "<Joins>" + view.Joins + "</Joins>";
			}
			SPQuery sPQuery = new SPQuery();
			sPQuery.ViewXml = view.PropertiesXml.Substring(0, view.PropertiesXml.Length - 2) + ">" + GetMultiFilter(empty, fieldName, current?.Request) + "<ViewFields><FieldRef Name='" + SPHttpUtility.HtmlEncode(fieldName) + "'/></ViewFields><RowLimit>" + text2 + "</RowLimit><ViewHeader><Fields><Field/></Fields></ViewHeader><ViewBody/><ViewFooter/><ViewEmpty><Fields><Field/></Fields></ViewEmpty>" + text3 + "</View>";
			string empty2 = string.Empty;
			if (HasExternalDataSource)
			{
				SPField fieldByInternalName = Fields.GetFieldByInternalName(fieldName);
				StringBuilder stringBuilder = new StringBuilder();
				stringBuilder.AppendFormat("<SELECT id=\"diidFilter{0}\" OnChange='FilterField(\"{1}\",\"{0}\",this.options[this.selectedIndex].value, this.selectedIndex);'dir=\"\">", fieldName, fieldByInternalName.Id.ToString("B"));
				stringBuilder.AppendFormat("<OPTION SELECTED value=\"\">{0}</OPTION>", WebPartPageResource.GetString("fld_all"));
				stringBuilder.Append(SPExternalList.RenderFilterOptions(sPQuery, ParentWeb, this, fieldName, dataFormDdwRuntime, string.Empty, clientRender: true));
				stringBuilder.Append("</SELECT>");
				empty2 = stringBuilder.ToString();
			}
			else
			{
				empty2 = RenderAsHtml(sPQuery, null, null, forceXslView: false, ecbMode: false, renderEcb: false, bProcessQString);
			}
			try
			{
				SPField fieldByInternalName2 = Fields.GetFieldByInternalName(fieldName);
				string text4 = fieldByInternalName2.GetCustomProperty("FilterAssemblyStrongName") as string;
				string text5 = fieldByInternalName2.GetCustomProperty("FilterClassName") as string;
				string text6 = "GetFilteringHtml";
				if (!string.IsNullOrEmpty(text4) && !string.IsNullOrEmpty(text5) && !string.IsNullOrEmpty(text6) && current != null && current.Request != null)
				{
					Assembly assembly = Assembly.Load(text4);
					Type type = assembly.GetType(text5);
					object[] parameters = new object[3]
					{
						empty2,
						fieldByInternalName2,
						current.Request.ServerVariables["QUERY_STRING"]
					};
					MethodInfo method = type.GetMethod(text6);
					return (string)method.Invoke(null, parameters);
				}
				return empty2;
			}
			catch
			{
				return empty2;
			}
		}
		catch
		{
		}
		return string.Empty;
	}

	internal static void PresetContext(HttpContext Context, SPList list, SPView view, string strOverrideScope, bool bProcessQString)
	{
		if (Context != null)
		{
			Context.Items["SPList"] = list;
		}
		if (!string.IsNullOrEmpty(strOverrideScope))
		{
			SPViewScope sPViewScope = SPViewScope.Default;
			view.Scope = strOverrideScope switch
			{
				"Recursive" => SPViewScope.Recursive, 
				"RecursiveAll" => SPViewScope.RecursiveAll, 
				"FilesOnly" => SPViewScope.FilesOnly, 
				_ => SPViewScope.Default, 
			};
		}
		if (bProcessQString && Context != null)
		{
			Context.Items["ProcessedViewXml"] = XsltListViewWebPart.GetFilteredViewXml(list, view, "<View><Query>" + view.Query + "</Query></View>");
		}
	}

	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	internal Stream RenderListFilterData([ClientCallableParameter(RESTfulParameterSource = RESTfulParameterSource.Path)] SPRenderListFilterDataParameters parameters)
	{
		if (parameters == null)
		{
			throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentNullException("parameters");
		}
		SPView sPView = null;
		if (parameters.ViewId != null)
		{
			sPView = Views[new Guid(parameters.ViewId)];
		}
		else if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPListPerfForOneDriveNext))
		{
			sPView = DefaultView;
		}
		string fieldInternalName = parameters.FieldInternalName;
		if (sPView == null)
		{
			throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentNullException("parameters.View");
		}
		if (fieldInternalName == null)
		{
			throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentNullException("parameters.Field");
		}
		bool bProcessQString = !string.IsNullOrEmpty(parameters.ProcessQStringToCAML);
		PresetContext(HttpContext.Current, this, sPView, parameters.OverrideScope, bProcessQString);
		ParentWeb.Request.SetVar(ParentWeb.Url, "Filter", "1");
		ParentWeb.Request.SetVar(ParentWeb.Url, "FilterOnly", "1");
		Microsoft.SharePoint.Client.ChunkStringBuilder chunkStringBuilder = new Microsoft.SharePoint.Client.ChunkStringBuilder();
		chunkStringBuilder.Append(GetDistinctValues(bProcessQString, sPView, fieldInternalName));
		return chunkStringBuilder.CreateUTF8ReadonlyStream();
	}

	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	internal Stream RenderListContextMenuData([ClientCallableParameter(RESTfulParameterSource = RESTfulParameterSource.Path)] SPRenderListContextMenuDataParameters parameters)
	{
		if (parameters == null)
		{
			throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentNullException("parameters");
		}
		SPView sPView = null;
		string field = parameters.Field;
		string itemId = parameters.ItemId;
		bool shouldGetCascadeDeleteWarningMessage = parameters.CascDelWarnMessage == "1";
		if (parameters.View != null)
		{
			sPView = Views[new Guid(parameters.View)];
		}
		if (sPView == null)
		{
			throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentNullException("parameters.View");
		}
		if (field == null)
		{
			throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentNullException("parameters.Field");
		}
		if (itemId == null)
		{
			throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentNullException("parameters.ItemId");
		}
		if (HttpContext.Current != null)
		{
			SPRequest request = ParentWeb.Request;
			string url = ParentWeb.Url;
			NameValueCollection nameValueCollection = ConvertToNameValueCollection(parameters);
			string[] allKeys = nameValueCollection.AllKeys;
			for (int i = 0; i < allKeys.Length; i++)
			{
				if (!string.IsNullOrEmpty(allKeys[i]))
				{
					string[] values = nameValueCollection.GetValues(allKeys[i]);
					request.SetVar(url, allKeys[i], values[0]);
				}
			}
		}
		Microsoft.SharePoint.Client.ChunkStringBuilder chunkStringBuilder = new Microsoft.SharePoint.Client.ChunkStringBuilder();
		TextWriter textWriter = chunkStringBuilder.CreateTextWriter(CultureInfo.InvariantCulture);
		RenderCtxMenuView(sPView, string.Empty, field, itemId, shouldGetCascadeDeleteWarningMessage, IsXslView: true, IsCSR: true, textWriter);
		if (RESTfulOperationContext.Current != null)
		{
			RESTfulOperationContext.Current.ResponseStreamContentType = "application/json; charset=utf-8";
		}
		textWriter.Close();
		return chunkStringBuilder.CreateUTF8ReadonlyStream();
	}

	internal void RenderEcbView(SPView View, string ViewId, bool IsXslView, bool ShouldGetCascadeDeleteWarningMessage, TextWriter writer)
	{
		SPQuery sPQuery = new SPQuery(View);
		string fieldName = null;
		string itemId = null;
		PopulateEcbQuery(View, sPQuery, IsXslView, fieldName, itemId, out var useXslRendering);
		switch (BaseTemplate)
		{
		case SPListTemplateType.SolutionCatalog:
			sPQuery.ViewFields += "<FieldRef Name='SolutionHash'/><FieldRef Name='Hash'/><FieldRef Name='SolutionGalleryItemId'/><FieldRef Name='Status'/>";
			break;
		case SPListTemplateType.Events:
			sPQuery.ViewFields += "<FieldRef Name='MasterSeriesItemID'/><FieldRef Name='EventType'/>";
			break;
		}
		if (View.RecurrenceRowset)
		{
			sPQuery.ExpandRecurrence = true;
			sPQuery.ViewFields += "<FieldRef Name='fRecurrence'/>";
		}
		if (ShouldGetCascadeDeleteWarningMessage)
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("<CascadeDeleteWarningMessage>");
			stringBuilder.Append(Microsoft.SharePoint.Utilities.SPUtility.GetCascadeDeleteWarningMessage(GetRelatedFields(SPRelationshipDeleteBehavior.Cascade), ParentWeb));
			stringBuilder.Append("</CascadeDeleteWarningMessage>");
			writer.Write(stringBuilder.ToString());
		}
		if (View.RecurrenceRowset)
		{
			sPQuery.ExpandRecurrence = true;
			sPQuery.ViewFields += "<FieldRef Name='fRecurrence'/>";
		}
		string value = RenderAsHtml(sPQuery, useXslRendering ? View : null, ViewId, useXslRendering, ecbMode: true, renderEcb: true, useXslRendering);
		writer.Write(value);
	}

	internal void RenderCtxMenuView(SPView View, string ViewId, string FieldName, string ItemId, bool ShouldGetCascadeDeleteWarningMessage, bool IsXslView, bool IsCSR, TextWriter writer)
	{
		SPQuery sPQuery = new SPQuery(View);
		PopulateEcbQuery(View, sPQuery, IsXslView, FieldName, ItemId, out var useXslRendering);
		int num = ItemId.IndexOf(".", StringComparison.Ordinal);
		string text = ItemId;
		if (num > 0)
		{
			sPQuery.ExpandRecurrence = true;
			text = text.Substring(0, num);
			num = ItemId.LastIndexOf(".", StringComparison.Ordinal);
			string text2 = ItemId.Substring(num + 1);
			sPQuery.Query = "<Where><And><Eq><FieldRef Name='ID'/><Value Type='Counter'>" + text + "</Value></Eq><DateRangesOverlap><FieldRef Name='EventDate'/><FieldRef Name='EndDate'/><FieldRef Name='RecurrenceID'/><Value Type='DateTime'>" + text2 + "</Value></DateRangesOverlap></And></Where>";
		}
		if (num > 0)
		{
			sPQuery.ViewFields += "<FieldRef Name='fRecurrence' />";
		}
		string text3 = RenderAsHtml(sPQuery, useXslRendering ? View : null, ViewId, useXslRendering, ecbMode: true);
		if (ShouldGetCascadeDeleteWarningMessage)
		{
			if (IsCSR)
			{
				text3 = text3.TrimEnd("}".ToCharArray()).TrimEnd() + ", \"CascadeDeleteWarningMessage\": \"" + Microsoft.SharePoint.JsonUtilities.JsonUtility.JsonEncode(Microsoft.SharePoint.Utilities.SPUtility.GetCascadeDeleteWarningMessage(GetRelatedFields(SPRelationshipDeleteBehavior.Cascade), ParentWeb)) + "\"}";
			}
			else
			{
				StringBuilder stringBuilder = new StringBuilder();
				stringBuilder.Append("<CascadeDeleteWarningMessage>");
				stringBuilder.Append(Microsoft.SharePoint.Utilities.SPUtility.GetCascadeDeleteWarningMessage(GetRelatedFields(SPRelationshipDeleteBehavior.Cascade), ParentWeb));
				stringBuilder.Append("</CascadeDeleteWarningMessage>");
				writer.Write(stringBuilder.ToString());
			}
		}
		writer.Write(text3);
	}

	private void PopulateEcbQuery(SPView View, SPQuery qry, bool IsXslView, string FieldName, string ItemId, out bool useXslRendering)
	{
		string text = FieldName;
		string text2 = string.Empty;
		useXslRendering = false;
		if (IsXslView)
		{
			text2 = " ListItemMenu=\"TRUE\" ";
			useXslRendering = true;
			if (string.IsNullOrEmpty(text))
			{
				SPFieldCollection fields = Fields;
				if (fields.GetFieldByInternalName("LinkFilename", bThrowException: false) != null && BaseType == SPBaseType.DocumentLibrary)
				{
					text = "LinkFilename";
				}
				else if (fields.GetFieldByInternalName("LinkDiscussionTitle", bThrowException: false) != null)
				{
					text = "LinkDiscussionTitle";
				}
				else if (fields.GetFieldByInternalName("DisplayResponse", bThrowException: false) != null)
				{
					text = "DisplayResponse";
				}
				else if (fields.GetFieldByInternalName("RefWhereabout", bThrowException: false) != null)
				{
					text = "RefWhereabout";
				}
				else if (fields.GetFieldByInternalName("LinkTitle", bThrowException: false) != null)
				{
					text = "LinkTitle";
				}
				else if (fields.GetFieldByInternalName("URLwMenu", bThrowException: false) != null)
				{
					text = "URLwMenu";
				}
				else
				{
					text2 += "LinkToItem=\"TRUE\" ";
				}
			}
			else if (!string.Equals("LinkFilename", text) && !string.Equals("LinkDiscussionTitle", text) && !string.Equals("DisplayResponse", text) && !string.Equals("URLwMenu", text) && !string.Equals("RefWhereabout", text) && !string.Equals("LinkTitle", text))
			{
				text2 += "LinkToItem=\"TRUE\" ";
			}
		}
		else
		{
			SPFieldCollection fields2 = Fields;
			if (string.Equals("LinkFilename", FieldName) || (string.IsNullOrEmpty(FieldName) && fields2.GetFieldByInternalName("LinkFilename2", bThrowException: false) != null && BaseType == SPBaseType.DocumentLibrary))
			{
				text = "LinkFilename2";
			}
			else if (string.Equals("LinkDiscussionTitle", FieldName) || (string.IsNullOrEmpty(FieldName) && fields2.GetFieldByInternalName("LinkDiscussionTitle2", bThrowException: false) != null))
			{
				text = "LinkDiscussionTitle2";
			}
			else if (string.Equals("DisplayResponse", FieldName) || (string.IsNullOrEmpty(FieldName) && fields2.GetFieldByInternalName("DisplayResponse2", bThrowException: false) != null))
			{
				text = "DisplayResponse2";
			}
			else if (string.Equals("RefWhereabout", FieldName) || (string.IsNullOrEmpty(FieldName) && fields2.GetFieldByInternalName("RefWhereabout2", bThrowException: false) != null))
			{
				text = "RefWhereabout2";
			}
			else if (string.Equals("LinkTitle", FieldName) || (string.IsNullOrEmpty(FieldName) && fields2.GetFieldByInternalName("LinkTitle2", bThrowException: false) != null))
			{
				text = "LinkTitle2";
			}
			else if (string.Equals("URLwMenu", FieldName) || (string.IsNullOrEmpty(FieldName) && fields2.GetFieldByInternalName("URLwMenu2", bThrowException: false) != null))
			{
				text = "URLwMenu2";
			}
			else
			{
				text2 = " ListItemMenu=\"TRUE\" LinkToItem=\"TRUE\"";
				useXslRendering = true;
			}
		}
		qry.ViewFields = "<FieldRef Name=\"" + text + "\"" + text2 + " />";
		if (!HasExternalDataSource)
		{
			qry.ViewFields += "<FieldRef Name=\"FileLeafRef\" Explicit=\"TRUE\"/><FieldRef Name=\"FSObjType\" Explicit=\"TRUE\"/><FieldRef Name=\"Created_x0020_Date\" Explicit=\"TRUE\"/><FieldRef Name=\"FileRef\" Explicit=\"TRUE\"/><FieldRef Name=\"FileDirRef\" Explicit=\"TRUE\"/><FieldRef Name=\"ID\" Explicit=\"TRUE\"/><FieldRef Name=\"ServerUrl\" Explicit=\"TRUE\"/><FieldRef Name=\"HTML_x0020_File_x0020_Type\" Explicit=\"TRUE\"/><FieldRef Name=\"File_x0020_Type\" Explicit=\"TRUE\"/><FieldRef Name=\"PermMask\" Explicit=\"TRUE\"/><FieldRef Name=\"Author\" Explicit=\"TRUE\"/><FieldRef Name=\"CheckedOutUserId\" Explicit=\"TRUE\"/><FieldRef Name=\"_SourceUrl\" Explicit=\"TRUE\"/><FieldRef Name=\"_HasCopyDestinations\" Explicit=\"TRUE\"/><FieldRef Name=\"_CopySource\" Explicit=\"TRUE\"/><FieldRef Name=\"_ModerationStatus\" Explicit=\"TRUE\"/><FieldRef Name=\"_UIVersion\" Explicit=\"TRUE\"/><FieldRef Name=\"ContentTypeId\" Explicit=\"TRUE\"/>";
		}
		if (ItemId != null)
		{
			if (HasExternalDataSource)
			{
				qry.Query = "<Where><Eq><FieldRef Name='BdcIdentity'/><Value Type='Text'>" + SPHttpUtility.UrlKeyValueDecode(ItemId) + "</Value></Eq></Where>";
			}
			else
			{
				qry.Query = "<Where><Eq><FieldRef Name='ID'/><Value Type='Counter'>" + ItemId + "</Value></Eq></Where>";
			}
		}
		EnsureEcbViewFieldsInOverrideSelectCommand(View, qry);
	}

	private void EnsureEcbViewFieldsInOverrideSelectCommand(SPView view, SPQuery qry)
	{
		string text = string.Empty;
		string text2 = string.Empty;
		try
		{
			SPFieldCollection fields = Fields;
			if (view == null || string.IsNullOrEmpty(view.OverrideSelectCommand) || qry == null || string.IsNullOrEmpty(qry.ViewFields) || fields.GetFieldByInternalName("CheckedOutUserId", bThrowException: false) == null)
			{
				return;
			}
			text = view.OverrideSelectCommand;
			text2 = qry.ViewFields;
			int num = text.IndexOf("<ViewFields>", StringComparison.OrdinalIgnoreCase);
			int num2 = text.IndexOf("</ViewFields>", StringComparison.OrdinalIgnoreCase);
			if (num > 0 && num2 > 0)
			{
				int count = num2 - num;
				int num3 = text.IndexOf("CheckedOutUserId", num, count, StringComparison.OrdinalIgnoreCase);
				if (-1 == num3)
				{
					string text3 = text.Substring(0, num + "<ViewFields>".Length) + qry.ViewFields + text.Substring(num2);
					ULS.SendTraceTag(4203344u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Medium, "InplaceViewEditor.EnsureEcbViewFieldsInOverrideSelectCommand: Replaced ViewFields with [{0}] in OverrideSelectCommand for ECB menu [{1}].  New OverrideSelectCommand[{2}]", qry.ViewFields, text, text3);
					view.OverrideSelectCommand = text3;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4203345u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.High, "InplaceViewEditor.EnsureEcbViewFieldsInOverrideSelectCommand: Failed add ECB ViewFields [{0}] to OverrideSelectCommand for ECB menu [{1}]: {2}", text2, text, ex.ToString());
		}
	}

	public string RenderListData(string viewXml, Guid viewId)
	{
		return RenderListData(viewXml, Views[viewId]);
	}

	private string RenderListDataPrivate(XsltListViewWebPart xslWebPart, SPView view, TextWriter writer)
	{
		StringWriter stringWriter = null;
		if (writer == null)
		{
			stringWriter = new StringWriter(CultureInfo.InvariantCulture);
			writer = stringWriter;
		}
		RenderListData(xslWebPart, view, writer);
		return stringWriter?.ToString();
	}

	private void OutputFieldList(TextWriter output, XmlNodeList fieldList, SPView view, XsltListViewWebPart webpart, bool bGroupField, bool bHasFilterRender)
	{
		int num = 0;
		foreach (XmlNode field in fieldList)
		{
			int num2 = 0;
			bool flag = true;
			output.Write("{");
			foreach (XmlAttribute attribute in field.Attributes)
			{
				if (flag)
				{
					flag = false;
				}
				else
				{
					output.Write(",\n");
				}
				output.Write("\"");
				string text = attribute.Name;
				if (string.CompareOrdinal(text, "ListItemMenu") == 0)
				{
					text = "listItemMenu";
				}
				output.Write(text);
				output.Write("\": \"");
				output.Write(JsonWriter.EscapeJScriptString(attribute.Value));
				output.Write("\"");
				num2++;
			}
			if (bGroupField)
			{
				output.Write(",\n\"GroupField\" : \"TRUE\"");
			}
			if (bHasFilterRender)
			{
				output.Write(",\n\"Filter\" : \"");
				output.Write(JsonWriter.EscapeJScriptString(SPListNavigator.RenderFilter(field.Attributes["Name"].Value, view, webpart)));
				output.Write("\"");
			}
			XmlAttribute xmlAttribute2 = field.Attributes["Type"];
			if (xmlAttribute2 != null && xmlAttribute2.Value == "Choice" && view.ParentList.Fields.TryGetFieldByStaticName(field.Attributes["Name"].Value) is SPFieldMultiChoice { Choices: var choices })
			{
				output.Write(",\n\"Choices\" : [");
				flag = true;
				StringEnumerator enumerator3 = choices.GetEnumerator();
				try
				{
					while (enumerator3.MoveNext())
					{
						string current = enumerator3.Current;
						if (flag)
						{
							flag = false;
						}
						else
						{
							output.Write(", ");
						}
						output.Write("\"");
						output.Write(JsonWriter.EscapeJScriptString(current));
						output.Write("\"");
					}
				}
				finally
				{
					if (enumerator3 is IDisposable disposable)
					{
						disposable.Dispose();
					}
				}
				output.Write("]");
			}
			output.Write("}\n");
			num++;
			if (num < fieldList.Count)
			{
				output.Write(",");
			}
		}
	}

	private void OutputArgument(ArgumentClassWrapper arc, TextWriter output, string argumentName)
	{
		OutputArgument(arc, output, argumentName, bCheckNull: false);
	}

	private void OutputArgument(ArgumentClassWrapper arc, TextWriter output, string argumentName, bool bCheckNull)
	{
		string value = arc.GetParameter(argumentName, string.Empty) as string;
		if (!bCheckNull || !string.IsNullOrEmpty(value))
		{
			output.Write(",\"");
			output.Write(argumentName);
			output.Write("\" : \"");
			output.Write(arc.GetParameter(argumentName, string.Empty));
			output.Write("\"\n");
		}
	}

	internal void RenderListSchema(XsltListViewWebPart xslWebPart, SPView view, TextWriter output)
	{
		if (xslWebPart == null || output == null || view == null)
		{
			return;
		}
		ArgumentClassWrapper arc = xslWebPart.Arc;
		bool flag = arc.GetParameter("Filter", string.Empty) as string == "1";
		output.Write("{ \"Field\": [ \n");
		XmlNodeList fieldList = xslWebPart.ListViewXmlDom.SelectNodes("ViewFields/FieldRef[not(@Explicit='TRUE')]");
		XmlNodeList xmlNodeList = xslWebPart.ListViewXmlDom.SelectNodes("ViewFields/FieldRef[@Explicit='TRUE'] | Query/GroupBy/FieldRef[not(@Name=ViewFields/FieldRef/@Name)]");
		OutputFieldList(output, fieldList, view, xslWebPart, bGroupField: false, flag);
		if (xmlNodeList.Count > 0)
		{
			output.Write(",");
		}
		OutputFieldList(output, xmlNodeList, view, xslWebPart, bGroupField: true, flag);
		output.Write("],");
		XmlNodeList xmlNodeList2 = xslWebPart.ListViewXmlDom.SelectNodes("Aggregations/FieldRef");
		if (xmlNodeList2.Count > 0)
		{
			output.Write("Aggregate : {");
			int num = 0;
			foreach (XmlNode item in xmlNodeList2)
			{
				output.Write("'");
				output.Write(item.Attributes["Name"].Value);
				output.Write("' : '");
				output.Write(item.Attributes["Type"].Value);
				output.Write("'");
				num++;
				if (num < xmlNodeList2.Count)
				{
					output.Write(",");
				}
			}
			output.Write("},");
		}
		output.Write("\"LCID\" : \"");
		output.Write(arc.GetParameter("LCID", string.Empty));
		output.Write("\"");
		OutputArgument(arc, output, "Userid");
		OutputArgument(arc, output, "PagePath");
		OutputArgument(arc, output, "ShowWebPart");
		OutputArgument(arc, output, "View");
		OutputArgument(arc, output, "RootFolderParam");
		OutputArgument(arc, output, "FieldSortParam");
		OutputArgument(arc, output, "HttpVDir");
		OutputArgument(arc, output, "IsDocLib");
		if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU24))
		{
			OutputArgument(arc, output, "IRMEnabled", bCheckNull: true);
		}
		output.Write(",\"UIVersion\" : \"");
		output.Write(arc.GetParameter("MasterVersion", string.Empty));
		output.Write("\",\"NoListItem\" : \"");
		object parameter = arc.GetParameter("NoAnnouncements", string.Empty);
		output.Write(JsonWriter.EscapeJScriptString((parameter != null) ? parameter.ToString() : string.Empty));
		output.Write("\",\"NoListItemHowTo\" : \"");
		parameter = arc.GetParameter("NoAnnouncementsHowTo", string.Empty);
		output.Write(JsonWriter.EscapeJScriptString((parameter != null) ? parameter.ToString() : string.Empty));
		output.Write("\"");
		XmlNode xmlNode2 = xslWebPart.ListViewXmlDom.SelectSingleNode("List");
		string[] array = new string[3] { "DefaultItemOpen", "ForceCheckout", "Direction" };
		foreach (string text in array)
		{
			output.Write(",\"" + text + "\" : \"");
			if (xmlNode2 != null)
			{
				XmlAttribute xmlAttribute = xmlNode2.Attributes[text];
				if (xmlAttribute != null)
				{
					output.Write(xmlAttribute.Value);
				}
			}
			output.Write("\"");
		}
		if (xslWebPart != null && xslWebPart.ShouldRenderAsParentHierarchy)
		{
			output.Write(",\"UseParentHierarchy\" : \"");
			output.Write(xslWebPart.ShouldRenderAsParentHierarchy ? "1" : "");
			output.Write("\"");
			StringCollection stringCollection = view.ViewFields.ToStringCollection();
			string value = null;
			if (stringCollection.Contains("LinkTitle"))
			{
				value = "LinkTitle";
			}
			else if (stringCollection.Contains("LinkTitleNoMenu"))
			{
				value = "LinkTitleNoMenu";
			}
			else if (stringCollection.Contains("Title"))
			{
				value = "Title";
			}
			if (!string.IsNullOrEmpty(value))
			{
				output.Write(",\"ParentHierarchyDisplayField\" : \"");
				output.Write(value);
				output.Write("\"");
			}
		}
		bool flag2 = false;
		if (view != null)
		{
			if (view.TabularView)
			{
				flag2 = true;
			}
		}
		else
		{
			XmlNode namedItem = xslWebPart.ListViewXmlDom.Attributes.GetNamedItem("TabularView");
			if (namedItem == null || string.Compare(namedItem.Value, "FALSE", StringComparison.OrdinalIgnoreCase) != 0)
			{
				XmlNode namedItem2 = xslWebPart.ListViewXmlDom.Attributes.GetNamedItem("BaseViewID");
				if (namedItem2 == null || !(namedItem2.Value == "0"))
				{
					flag2 = true;
				}
			}
		}
		output.Write(",\"TabularView\" : \"");
		output.Write(flag2 ? "1" : "0");
		output.Write("\"");
		string text2 = arc.GetParameter("EffectivePresenceEnabled", string.Empty) as string;
		if (!string.IsNullOrEmpty(text2) && text2 == "1")
		{
			output.Write(",\"EffectivePresenceEnabled\" : \"");
			output.Write(arc.GetParameter("EffectivePresenceEnabled", string.Empty));
			output.Write("\"");
		}
		if (flag)
		{
			OutputArgument(arc, output, "Filter");
		}
		OutputArgument(arc, output, "PresenceAlt", bCheckNull: true);
		OutputArgument(arc, output, "UserVanilla", bCheckNull: true);
		OutputArgument(arc, output, "UserDispUrl", bCheckNull: true);
		OutputArgument(arc, output, "SelectedID", bCheckNull: true);
		OutputArgument(arc, output, "ListRight_AddListItems", bCheckNull: true);
		OutputArgument(arc, output, "FolderRight_AddListItems", bCheckNull: true);
		if (xslWebPart.InplaceSearchEnabled)
		{
			output.Write(",\"InplaceSearchEnabled\" : \"1\"\n");
		}
		if (xslWebPart.hasTitleField)
		{
			output.Write(",\"HasTitle\" : \"1\"\n");
		}
		if (view.ViewSupportsStrikeThroughOnCompleted)
		{
			output.Write(",\"StrikeThroughOnCompletedEnabled\" : \"1\"\n");
		}
		if (xslWebPart.ClientRender && !xslWebPart.DisableViewSelectorMenu)
		{
			if (xslWebPart.UseFullPivotViewSelector)
			{
				OutputArgument(arc, output, "RenderViewSelectorPivotMenu", bCheckNull: true);
				OutputArgument(arc, output, "ViewSelectorPivotMenuOptions", bCheckNull: true);
			}
			else
			{
				OutputArgument(arc, output, "RenderViewSelectorPivotMenuAsync", bCheckNull: true);
				OutputArgument(arc, output, "ViewSelector_ViewParameters", bCheckNull: true);
			}
		}
		OutputArgument(arc, output, "RenderSaveAsNewViewButton", bCheckNull: true);
		XmlNode xmlNode3 = xslWebPart.ListViewXmlDom.SelectSingleNode("Query/GroupBy/FieldRef[1]");
		if (xmlNode3 != null)
		{
			output.Write(",\"group1\" : \"");
			output.Write(xmlNode3.Attributes["Name"].Value);
			output.Write("\"");
		}
		XmlNode xmlNode4 = xslWebPart.ListViewXmlDom.SelectSingleNode("Query/GroupBy/FieldRef[2]");
		if (xmlNode4 != null)
		{
			output.Write(",\"group2\" : \"");
			output.Write(xmlNode4.Attributes["Name"].Value);
			output.Write("\"");
		}
		XmlNode xmlNode5 = xslWebPart.ListViewXmlDom.SelectSingleNode("Query/GroupBy[@Collapse='TRUE']");
		if (xmlNode5 != null)
		{
			output.Write(",\"Collapse\" : \"TRUE\"");
		}
		output.Write(",\"Toolbar\" : \"");
		output.Write(view.ToolbarType);
		output.WriteLine("\"");
		if (xslWebPart.SPList != null && xslWebPart.SPList.FetchPropertyBagForListView)
		{
			output.Write(",\"PropertyBag\" : ");
			output.Write("{");
			IDictionaryEnumerator enumerator2 = xslWebPart.SPList.Properties.GetEnumerator();
			bool flag3 = true;
			while (enumerator2.MoveNext())
			{
				string text3 = enumerator2.Key.ToString();
				if (!string.IsNullOrEmpty(text3))
				{
					if (flag3)
					{
						flag3 = false;
					}
					else
					{
						output.Write(",");
					}
					output.Write("\"");
					output.Write(JsonWriter.EscapeJScriptString(text3));
					output.Write("\":\"");
					string text4 = ((enumerator2.Value != null) ? enumerator2.Value.ToString() : string.Empty);
					if (!string.IsNullOrEmpty(text4))
					{
						output.Write(JsonWriter.EscapeJScriptString(text4));
					}
					output.Write("\"");
				}
			}
			output.Write("}");
		}
		output.Write("}");
	}

	private void RenderFolderPermissions(string rootfolder, TextWriter output)
	{
		SPContext current = SPContext.Current;
		ulong num;
		if (current != null && (rootfolder.Equals(current.QueryStringRootFolderUrl) || (rootfolder.Equals("*") && current.QueryStringRootFolderUrl.Equals(""))))
		{
			num = (ulong)EffectiveFolderPermissions;
		}
		else
		{
			string strUrl = (string.IsNullOrEmpty(rootfolder) ? RootFolderUrl : rootfolder);
			SPFolder sPFolder = new SPFolder(ParentWeb, strUrl, bServerRel: true);
			num = (ulong)sPFolder.EffectiveRawPermissions;
		}
		output.WriteLine("\"FolderPermissions\" : \"0x{0}\"", num.ToString("x", NumberFormatInfo.InvariantInfo));
	}

	internal bool RenderListData(XsltListViewWebPart xslWebPart, SPView view, TextWriter output)
	{
		if (xslWebPart == null || view == null || output == null)
		{
			return false;
		}
		IEnumerator<IHierarchyQueryNode> hierarchyNodes = null;
		bool flag = false;
		bool flag2 = xslWebPart.ShouldRenderAsParentHierarchy && xslWebPart.GridDataSerializer != null;
		if (flag2)
		{
			int num = SPRequestParameterUtility.GetValue<int>(xslWebPart.CurrentContext.Request, "FirstRow");
			if (num < 1)
			{
				num = 1;
			}
			hierarchyNodes = xslWebPart.GridDataSerializer.GetHierarchyQueryInterface().GetPagedHierachyRows(num - 1, (int)view.RowLimit).GetEnumerator();
		}
		SPListNavigator navigator = xslWebPart.SingleDataSource.GetXPathNavigator() as SPListNavigator;
		XmlDocument xmlDocument = null;
		output.Write("{ \"Row\" : \n");
		if (navigator == null || navigator.ListItems == null || navigator.ListItems.Count == 0)
		{
			output.Write("[]");
			if (xslWebPart.ParameterValues.GetAt(DataFormWebPart.DVT_FILTERLINK) != null)
			{
				output.Write(",\"FilterLink\" : \"");
				output.Write(xslWebPart.ParameterValues.GetAt(DataFormWebPart.DVT_FILTERLINK));
				output.Write("\"");
			}
			if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.OneDriveNext))
			{
				output.Write(",");
				RenderFolderPermissions(xslWebPart.RootFolder, output);
			}
			AddFilterFields(xslWebPart, output);
		}
		else
		{
			output.Write("[");
			Dictionary<int, int> idToRowIndexMap = null;
			if (xslWebPart.ShouldRenderAsParentHierarchy)
			{
				idToRowIndexMap = new Dictionary<int, int>();
				int num2 = -1;
				for (int i = 0; i < navigator.AttributeNames.Count; i++)
				{
					if (((SchemaFieldInfo)navigator.AttributeNames[0]).spField.Id == SPBuiltInFieldId.ID)
					{
						num2 = i;
						break;
					}
				}
				if (num2 < 0)
				{
					throw new InvalidOperationException("Can't create a hierarchy list without the ID field.");
				}
				for (int j = 0; j < navigator.ListItems.Count; j++)
				{
					navigator._rowIndex = j;
					idToRowIndexMap.Add(Convert.ToInt32(navigator.GetRowValue(num2), CultureInfo.InvariantCulture), j);
				}
			}
			Func<bool> func = ((hierarchyNodes != null) ? ((Func<bool>)delegate
			{
				if (hierarchyNodes.MoveNext())
				{
					navigator._rowIndex = idToRowIndexMap[(int)hierarchyNodes.Current.Key];
					return true;
				}
				return false;
			}) : ((Func<bool>)delegate
			{
				if (navigator._rowIndex + 1 < navigator.ListItems.Count)
				{
					navigator._rowIndex++;
					return true;
				}
				return false;
			}));
			PageImpressionList pageImpressionList = xslWebPart.AddPageImpressionList();
			string text = null;
			string text2 = null;
			bool flag3 = false;
			if (PageImpressionManager == null)
			{
				PageImpressionManager = PageImpressionManager.GetCurrent(xslWebPart.Page);
			}
			if (PageImpressionManager != null && PageImpressionManager.Page != null)
			{
				flag3 = PageImpressionManager.Page.IsPaging();
				text2 = PageImpressionManager.Page.PageCorrelationId.ToString();
				text = PageImpressionManager.Page.BasePageCorrelationId.ToString();
			}
			bool flag4 = true;
			navigator._rowIndex = -1;
			navigator._groupIndex = 0;
			while (func())
			{
				PageImpressionListItem pageImpressionListItem = null;
				if (pageImpressionList != null)
				{
					pageImpressionListItem = pageImpressionList.AddListItem();
				}
				if (flag4)
				{
					output.WriteLine("{");
				}
				else
				{
					output.WriteLine(",{");
				}
				if (navigator._dsManager._groupInfo != null)
				{
					if (navigator.IsRowNewGroup(navigator._dsManager._groupInfo, navigator._dsManager._groupName))
					{
						navigator._groupIndex++;
						navigator._groupIndex2 = 1;
					}
					else if (navigator.IsRowNewGroup(navigator._dsManager._groupInfo2, navigator._dsManager._groupName2))
					{
						navigator._groupIndex2++;
					}
				}
				if (hierarchyNodes != null)
				{
					output.WriteLine("\"{0}\": \"{1}\",", JsonWriter.EscapeJScriptString("outlineLevel"), JsonWriter.EscapeJScriptString(hierarchyNodes.Current.OutlineLevel.ToString(CultureInfo.InvariantCulture)));
					if (hierarchyNodes.Current.IsParent)
					{
						output.WriteLine("\"{0}\": \"{1}\",", JsonWriter.EscapeJScriptString("isParent"), JsonWriter.EscapeJScriptString("1"));
					}
					if (hierarchyNodes.Current.ParentKey != null)
					{
						output.WriteLine("\"{0}\": \"{1}\",", JsonWriter.EscapeJScriptString("parentID"), JsonWriter.EscapeJScriptString(hierarchyNodes.Current.ParentKey.ToString()));
					}
					if (hierarchyNodes.Current.OutlineLevel > 1)
					{
						flag = true;
					}
				}
				bool flag5 = false;
				string originalValue = string.Empty;
				string bdcIdentity = string.Empty;
				ArrayList arrayList = new ArrayList(SPExternalList.AdditionalExternalListField.Keys);
				for (int num3 = 0; num3 < navigator.AttributeNames.Count; num3++)
				{
					SchemaFieldInfo schemaFieldInfo = (SchemaFieldInfo)navigator.AttributeNames[num3];
					SPField spField = schemaFieldInfo.spField;
					string empty = string.Empty;
					string fieldName = schemaFieldInfo.fieldName;
					try
					{
						if (spField == null || schemaFieldInfo.spField is SPBusinessDataField || spField.Type != SPFieldType.Invalid || !string.IsNullOrEmpty(spField.JSLink))
						{
							if (spField != null && spField.HasJSonRenderer && !schemaFieldInfo.bDotField && schemaFieldInfo.virtualField == VirtualFieldType.None && !spField.IsStrFileRef && !(spField is SPFieldModStat))
							{
								spField.IsXLVWPRendering = true;
								if (spField is SPFieldUser sPFieldUser)
								{
									sPFieldUser.m_listItems = navigator.ListItems;
									sPFieldUser.m_rowIndex = navigator._rowIndex;
									sPFieldUser.m_fieldIndex = schemaFieldInfo.fieldIndex;
								}
								object rowValue = navigator.GetRowValue(schemaFieldInfo);
								output.WriteLine("\"{0}\": {1}{2}", JsonWriter.EscapeJScriptString(schemaFieldInfo.fieldName), spField.RenderFieldValueAsJson(rowValue), (num3 < navigator.AttributeNames.Count - 1 || pageImpressionListItem != null) ? "," : string.Empty);
								pageImpressionListItem?.AddField(schemaFieldInfo.fieldName, rowValue);
								continue;
							}
							empty = schemaFieldInfo.fieldRenderer.RenderField(schemaFieldInfo, navigator);
							if (spField != null && spField.ParentList is SPDocumentLibrary && spField.InternalName == "FileLeafRef" && spField.Title == "Name" && Microsoft.SharePoint.Utilities.SPUtility.NeedsClientFileRestore(empty))
							{
								empty = Microsoft.SharePoint.Utilities.SPUtility.GetOriginalClientFilename(empty, encoded: false);
							}
						}
						else
						{
							if (xmlDocument == null)
							{
								string s = RenderAsHtml(new SPQuery(view), view, view.InternalName, forceXslView: true, ecbMode: false, renderEcb: false, ignoreQString: false, renderForRenderListData: true, forceXslRender: true);
								xmlDocument = new XmlDocument();
								using XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(s));
								xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
								xmlDocument.Load(xmlTextReader);
							}
							string empty2 = string.Empty;
							empty2 = ((!HasExternalDataSource) ? navigator.ListItems[navigator._rowIndex].ID.ToString(NumberFormatInfo.InvariantInfo) : navigator.ListItems[navigator._rowIndex].m_bdcid);
							XmlNode xmlNode = xmlDocument.SelectSingleNode("rows/row/field[@name='" + schemaFieldInfo.spField.InternalName + "' and @rowid='" + empty2 + "']");
							empty = xmlNode.InnerText;
						}
					}
					catch (Exception)
					{
						empty = string.Empty;
					}
					pageImpressionListItem?.AddField(fieldName, empty);
					if (HasExternalDataSource)
					{
						if (fieldName == "BdcIdentity")
						{
							bdcIdentity = empty;
						}
						else
						{
							if (!flag5)
							{
								flag5 = true;
								originalValue = empty;
							}
							arrayList.Remove(fieldName);
							empty = GetValueForAdditionalExternalListField(fieldName, bdcIdentity, empty);
						}
					}
					output.WriteLine("\"{0}\": \"{1}\"{2}", JsonWriter.EscapeJScriptString(fieldName), JsonWriter.EscapeJScriptString(empty), (num3 < navigator.AttributeNames.Count - 1 || pageImpressionListItem != null) ? "," : string.Empty);
				}
				if (pageImpressionListItem != null)
				{
					output.WriteLine("\"{0}\": \"{1}\"", JsonWriter.EscapeJScriptString("piCD"), JsonWriter.EscapeJScriptString(pageImpressionListItem.GetItemClickData()));
					if (flag3 && !string.IsNullOrEmpty(text2))
					{
						output.WriteLine(",");
						output.WriteLine("\"{0}\": \"{1}\"", JsonWriter.EscapeJScriptString("piPC"), JsonWriter.EscapeJScriptString(text2));
					}
				}
				if (HasExternalDataSource)
				{
					int count = arrayList.Count;
					if (count > 0)
					{
						output.WriteLine(",");
						for (int num4 = 0; num4 < count; num4++)
						{
							string text3 = (string)arrayList[num4];
							string valueForAdditionalExternalListField = GetValueForAdditionalExternalListField(text3, bdcIdentity, originalValue);
							output.WriteLine("\"{0}\": \"{1}\"{2}", JsonWriter.EscapeJScriptString(text3), JsonWriter.EscapeJScriptString(valueForAdditionalExternalListField), (num4 < count - 1) ? "," : string.Empty);
						}
					}
				}
				output.WriteLine("}");
				flag4 = false;
			}
			output.Write("],");
			xslWebPart.PostQueryPagingProcess();
			int num5 = (flag2 ? SPRequestParameterUtility.GetValue<int>(xslWebPart.CurrentContext.Request, "FirstRow") : Convert.ToInt32(xslWebPart._firstRow, CultureInfo.InvariantCulture));
			if (num5 < 1)
			{
				num5 = 1;
			}
			output.WriteLine("\"FirstRow\" : {0},", num5);
			if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.OneDriveNext))
			{
				RenderFolderPermissions(xslWebPart.RootFolder, output);
				output.Write(",");
			}
			int num7;
			if (!flag2)
			{
				XmlNode xmlNode2 = xslWebPart.ListViewXmlDom.SelectSingleNode("Query/GroupBy[@Collapse='TRUE']");
				int num6 = ((navigator._groupIndex == 0 || xmlNode2 == null || HasExternalDataSource) ? navigator.RowCount : navigator._groupIndex);
				num7 = num5 + num6 - 1;
				if (BaseTemplate == SPListTemplateType.DiscussionBoard && view.IncludeRootFolder)
				{
					num7--;
				}
			}
			else
			{
				num7 = Math.Min(num5 + (int)view.RowLimit - 1, xslWebPart.GridDataSerializer.ExplicitRowFilterCount.Value);
			}
			output.WriteLine("\"LastRow\" : {0}", num7);
			StringBuilder stringBuilder = new StringBuilder();
			StringBuilder sb = new StringBuilder();
			string currentFilterOperationsQString = xslWebPart.CurrentFilterOperationsQString;
			string value = null;
			if (flag2 && HttpContext.Current != null)
			{
				value = string.Format(CultureInfo.InvariantCulture, "SortField={0}&SortDir={1}&", new object[2]
				{
					SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "SortField"),
					SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "SortDir")
				});
			}
			string remoteListQueryStringParameters = Microsoft.SharePoint.Utilities.SPUtility.GetRemoteListQueryStringParameters(includeRemoteFolderId: true, includeMountPointPrefix: true);
			if (num5 > 1 && !flag2)
			{
				output.Write(",\"PrevHref\" : \"");
				stringBuilder.Append(xslWebPart._pagePath);
				stringBuilder.Append("?");
				stringBuilder.Append(xslWebPart.ParameterValues.GetAt(DataFormWebPart.DVT_PREVPAGEDATA));
				xslWebPart.SetShowWebPart(out sb);
				if (sb != null)
				{
					stringBuilder.Append(sb.ToString());
				}
				stringBuilder.Append("&PageFirstRow=");
				int num8 = num5 - (int)(((int)xslWebPart.RealRowLimit > 0) ? xslWebPart.RealRowLimit : view.RowLimit);
				if (num8 <= 0)
				{
					num8 = 1;
				}
				stringBuilder.Append(num8);
				stringBuilder.Append("&");
				if ((!SPRequestModule.IsCsomRestRequest(HttpContext.Current) || VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPListPerfForOneDriveNext)) && !string.IsNullOrEmpty(currentFilterOperationsQString))
				{
					stringBuilder.Append(currentFilterOperationsQString + "&");
				}
				stringBuilder.Append("View=");
				stringBuilder.Append(view.ID);
				if (!string.IsNullOrEmpty(text))
				{
					stringBuilder.Append("&");
					stringBuilder.Append("BpId");
					stringBuilder.Append("=");
					stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(text));
				}
				if (HasExternalDataSource)
				{
					if (!string.IsNullOrWhiteSpace(xslWebPart.ParameterValues.GetAt("dvt_sortdir")))
					{
						string text4 = xslWebPart.ParameterValues.GetAt("dvt_sortdir");
						if (text4.Equals(BaseXsltListWebPart.DESCENDING, StringComparison.OrdinalIgnoreCase))
						{
							text4 = BaseXsltListWebPart.DESC;
						}
						else if (text4.Equals(BaseXsltListWebPart.ASCENDING, StringComparison.OrdinalIgnoreCase))
						{
							text4 = BaseXsltListWebPart.ASC;
						}
						stringBuilder.AppendFormat("&{0}={1}", BaseXsltListWebPart.SORTDIR, text4);
					}
					if (!string.IsNullOrWhiteSpace(xslWebPart.ParameterValues.GetAt("dvt_sortfield")))
					{
						stringBuilder.AppendFormat("&{0}={1}", BaseXsltListWebPart.SORTFIELD, xslWebPart.ParameterValues.GetAt("dvt_sortfield"));
					}
				}
				if (remoteListQueryStringParameters != null)
				{
					stringBuilder.Append(remoteListQueryStringParameters);
				}
				output.Write(JsonWriter.EscapeJScriptString(stringBuilder.ToString()));
				output.Write("\"\n");
			}
			else if (num5 > 1 && flag2)
			{
				output.Write(",\"PrevHref\" : \"");
				stringBuilder.Append(xslWebPart._pagePath);
				stringBuilder.Append("?FirstRow=");
				stringBuilder.Append(Math.Max(num5 - view.RowLimit, 1L));
				if (!string.IsNullOrEmpty(text))
				{
					stringBuilder.Append("&");
					stringBuilder.Append("BpId");
					stringBuilder.Append("=");
					stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(text));
				}
				stringBuilder.Append("&");
				stringBuilder.Append(currentFilterOperationsQString);
				stringBuilder.Append(value);
				if (remoteListQueryStringParameters != null)
				{
					stringBuilder.Append(remoteListQueryStringParameters);
				}
				output.Write(JsonWriter.EscapeJScriptString(stringBuilder.ToString()));
				output.Write("\"\n");
			}
			if (xslWebPart.ParameterValues.GetAt(DataFormWebPart.DVT_NEXTPAGEDATA) != null && view.Paged && !flag2)
			{
				stringBuilder = new StringBuilder();
				output.Write(",\"NextHref\" : \"");
				stringBuilder.Append(xslWebPart._pagePath);
				stringBuilder.Append("?");
				stringBuilder.Append(xslWebPart.ParameterValues.GetAt(DataFormWebPart.DVT_NEXTPAGEDATA));
				if (sb != null)
				{
					stringBuilder.Append(sb.ToString());
				}
				stringBuilder.Append("&PageFirstRow=");
				int value2 = num7 + 1;
				stringBuilder.Append(value2);
				stringBuilder.Append("&");
				if ((!SPRequestModule.IsCsomRestRequest(HttpContext.Current) || VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPListPerfForOneDriveNext)) && !string.IsNullOrEmpty(currentFilterOperationsQString))
				{
					stringBuilder.Append(currentFilterOperationsQString + "&");
				}
				stringBuilder.Append("View=");
				stringBuilder.Append(view.ID);
				if (!string.IsNullOrEmpty(text))
				{
					stringBuilder.Append("&");
					stringBuilder.Append("BpId");
					stringBuilder.Append("=");
					stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(text));
				}
				if (HasExternalDataSource)
				{
					if (!string.IsNullOrWhiteSpace(xslWebPart.ParameterValues.GetAt("dvt_sortdir")))
					{
						string text5 = xslWebPart.ParameterValues.GetAt("dvt_sortdir");
						if (text5.Equals(BaseXsltListWebPart.DESCENDING, StringComparison.OrdinalIgnoreCase))
						{
							text5 = BaseXsltListWebPart.DESC;
						}
						else if (text5.Equals(BaseXsltListWebPart.ASCENDING, StringComparison.OrdinalIgnoreCase))
						{
							text5 = BaseXsltListWebPart.ASC;
						}
						stringBuilder.AppendFormat("&{0}={1}", BaseXsltListWebPart.SORTDIR, text5);
					}
					if (!string.IsNullOrWhiteSpace(xslWebPart.ParameterValues.GetAt("dvt_sortfield")))
					{
						stringBuilder.AppendFormat("&{0}={1}", BaseXsltListWebPart.SORTFIELD, xslWebPart.ParameterValues.GetAt("dvt_sortfield"));
					}
				}
				if (remoteListQueryStringParameters != null)
				{
					stringBuilder.Append(remoteListQueryStringParameters);
				}
				output.Write(JsonWriter.EscapeJScriptString(stringBuilder.ToString()));
				output.Write("\"\n");
			}
			else if (flag2 && num7 != xslWebPart.GridDataSerializer.ExplicitRowFilterCount.Value && view.Paged)
			{
				stringBuilder = new StringBuilder();
				output.Write(",\"NextHref\" : \"");
				stringBuilder.Append(xslWebPart._pagePath);
				stringBuilder.Append("?FirstRow=");
				stringBuilder.Append(num7 + 1);
				if (!string.IsNullOrEmpty(text))
				{
					stringBuilder.Append("&");
					stringBuilder.Append("BpId");
					stringBuilder.Append("=");
					stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(text));
				}
				stringBuilder.Append("&");
				stringBuilder.Append(currentFilterOperationsQString);
				stringBuilder.Append(value);
				if (remoteListQueryStringParameters != null)
				{
					stringBuilder.Append(remoteListQueryStringParameters);
				}
				output.Write(JsonWriter.EscapeJScriptString(stringBuilder.ToString()));
				output.Write("\"\n");
			}
			if (xslWebPart.ParameterValues.GetAt(DataFormWebPart.DVT_FILTERLINK) != null)
			{
				output.Write(",\"FilterLink\" : \"");
				output.Write(JsonWriter.EscapeJScriptString(xslWebPart.ParameterValues.GetAt(DataFormWebPart.DVT_FILTERLINK)));
				output.Write("\"\n");
			}
			if (xslWebPart.ParameterValues.GetAt("dvt_sortfield") != null)
			{
				output.Write(",\"SortField\" : \"");
				output.Write(JsonWriter.EscapeJScriptString(xslWebPart.ParameterValues.GetAt("dvt_sortfield")));
				output.Write("\"\n");
			}
			AddFilterFields(xslWebPart, output);
			if (xslWebPart.ParameterValues.GetAt("dvt_sortdir") != null)
			{
				output.Write(",\"SortDir\" : \"");
				output.Write(JsonWriter.EscapeJScriptString(xslWebPart.ParameterValues.GetAt("dvt_sortdir")));
				output.Write("\"\n");
			}
			output.Write(",\"ForceNoHierarchy\" : \"");
			output.Write((!flag2) ? "1" : "");
			output.Write("\"\n");
			output.Write(",\"HierarchyHasIndention\" : \"");
			output.Write(flag ? "1" : "");
			output.Write("\"\n");
		}
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU22) && Microsoft.SharePoint.Utilities.SPUtility.IsCompatibilityLevel15Up && CurrentFolderId != 0)
		{
			output.Write(",\"FolderId\" : \"");
			output.Write(CurrentFolderId.ToString());
			output.Write("\"\n");
		}
		output.Write("\n}");
		return true;
	}

	private void AddFilterFields(BaseXsltListWebPart xslWebPart, TextWriter output)
	{
		string filterFields = xslWebPart.FilterFields;
		if (!string.IsNullOrEmpty(filterFields))
		{
			output.Write(",\"FilterFields\" : \"");
			output.Write(JsonWriter.EscapeJScriptString(filterFields));
			output.Write("\"\n");
		}
	}

	private string GetValueForAdditionalExternalListField(string fieldName, string bdcIdentity, string originalValue)
	{
		string result = originalValue;
		switch (fieldName)
		{
		case "ID":
			result = bdcIdentity;
			break;
		case "ContentTypeId":
			result = "0x0";
			break;
		case "ContentType":
			result = "Item";
			break;
		case "PermMask":
			result = "0x" + ((ulong)EffectiveBasePermissionsForUI).ToString("x", NumberFormatInfo.InvariantInfo);
			break;
		case "FSObjType":
			result = "0";
			break;
		case "Attachments":
			result = "0";
			break;
		}
		return result;
	}

	private string RenderListData(string viewXml, SPView view)
	{
		return RenderListData(viewXml, view, ecbMode: false, null, null);
	}

	private string RenderListData(string viewXml, SPView view, bool ecbMode, SPRenderListDataParameters parameters, TextWriter writer)
	{
		XsltListViewWebPart xslWebPart;
		return RenderListData(viewXml, view, ecbMode, parameters, writer, out xslWebPart);
	}

	private string RenderListData(string viewXml, SPView view, bool ecbMode, SPRenderListDataParameters parameters, TextWriter writer, out XsltListViewWebPart xslWebPart)
	{
		SPWeb web = Lists.Web;
		xslWebPart = InstantiateViewWithProperty(view, web, viewXml);
		xslWebPart.ClientRender = true;
		xslWebPart.RenderDataFromDataSource = true;
		xslWebPart.ecbmode = ecbMode;
		xslWebPart.RenderListDataParameters = parameters;
		IDataSource dataSource = xslWebPart.GetDataSource();
		if (dataSource != null && !string.IsNullOrEmpty(view.OverrideSelectCommand) && dataSource is SPDataSource sPDataSource)
		{
			sPDataSource.SelectCommand = view.OverrideSelectCommand;
			sPDataSource.Scope = view.Scope;
			xslWebPart.HasOverrideSelectCommand = true;
		}
		xslWebPart.ResolveQueryStringsToParameterValues();
		xslWebPart.ResolveParameterBindingsToParameterValues();
		if (xslWebPart.ShouldRenderAsParentHierarchy)
		{
			xslWebPart.EnsureJSonObject();
		}
		return RenderListDataPrivate(xslWebPart, view, writer);
	}

	/// <summary>Returns a string representation of the specified query in HTML format.  </summary>
	/// <returns>A string representation of the query in HTML format.  </returns>
	/// <param name="query">An <see cref="T:Microsoft.SharePoint.SPQuery" /> object that represents the query.      </param>
	public string RenderAsHtml(SPQuery query)
	{
		SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.Query.Items.Html.Format");
		if (HasExternalDataSource)
		{
			SPExternalList.ThrowNotSupportedExceptionForMethod("RenderAsHtml", GetType());
		}
		return RenderAsHtml(query, null);
	}

	internal string RenderAsHtml(SPQuery query, SPView view)
	{
		return RenderAsHtml(query, view, null, forceXslView: false, ecbMode: false);
	}

	internal string RenderAsHtml(SPQuery query, SPView view, string viewGuid)
	{
		return RenderAsHtml(query, view, viewGuid, forceXslView: false, ecbMode: false);
	}

	internal string RenderAsHtml(SPQuery query, SPView view, string viewGuid, bool forceXslView, bool ecbMode)
	{
		return RenderAsHtml(query, view, viewGuid, forceXslView, ecbMode, renderEcb: true, ignoreQString: false);
	}

	internal string RenderAsHtml(SPQuery query, SPView view, string viewGuid, bool forceXslView, bool ecbMode, bool renderEcb, bool ignoreQString)
	{
		return RenderAsHtml(query, view, viewGuid, forceXslView, ecbMode, renderEcb, ignoreQString, renderForRenderListData: false, forceXslRender: false);
	}

	internal string RenderAsHtml(SPQuery query, SPView view, string viewGuid, bool forceXslView, bool ecbMode, bool renderEcb, bool ignoreQString, bool renderForRenderListData, bool forceXslRender)
	{
		string text = null;
		SPWeb web = Lists.Web;
		string text2 = null;
		text2 = ((!forceXslView && view != null) ? view.SchemaXml : query.ViewXml);
		string text3 = null;
		if (view != null)
		{
			_ = view.ID;
			text3 = view.InternalName;
		}
		if (SPMeeting.IsMeetingWorkspaceWeb(web))
		{
			web.MeetingInformation.InitInstanceInfo();
		}
		HttpContext current = HttpContext.Current;
		if (current != null)
		{
			SPSecurity.SetListInHttpContext(current, InternalName);
			string text4 = SPAlternateUrl.ContextUri.ToString();
			bool? flag = SPRequestParameterUtility.TryGetValue<bool?>(current.Request, "ShowInGrid", SPRequestParameterSource.QueryStringValues);
			bool gridView = flag.HasValue && flag.Value;
			SetViewRenderQueryParameters(current, text4, web, InternalName, (text3 != null) ? text3 : viewGuid, view, gridView);
			if (ignoreQString)
			{
				web.Request.SetVar(text4, "IgnoreQString", "True");
			}
		}
		if (forceXslView || (view != null && view.IsXslView))
		{
			bool flag2 = SPRequestParameterUtility.HasParameter(current.Request, "IsCSR");
			bool flag3 = SPRequestParameterUtility.HasParameter(current.Request, "IsRibbon");
			bool flag4 = SPRequestParameterUtility.QueryStringEquals(current.Request, "Cmd", "Grid", StringComparison.OrdinalIgnoreCase);
			bool flag5 = SPRequestParameterUtility.QueryStringEquals(current.Request, "Cmd", "GridCSRHybrid", StringComparison.OrdinalIgnoreCase);
			if (ecbMode && flag2 && !flag3)
			{
				if (SPRequestParameterUtility.QueryStringEquals(current.Request, "CustomAction", "TRUE", StringComparison.OrdinalIgnoreCase))
				{
					text = SPCustomActionElement.RenderECBItemsAsHtml(ParentWeb, this);
					text += "<CustomAction/>";
				}
				if (!HasExternalDataSource)
				{
					text += RenderListData(text2, view, ecbMode, null, null);
				}
			}
			else
			{
				if (ecbMode || flag4 || flag5 || !flag2 || flag3 || forceXslRender)
				{
					XsltListViewWebPart xsltListViewWebPart = InstantiateViewWithProperty(view, web, text2);
					xsltListViewWebPart.InGridMode = flag4;
					xsltListViewWebPart.ecbmode = ecbMode;
					xsltListViewWebPart.renderForRenderListData = renderForRenderListData;
					IDataSource dataSource = xsltListViewWebPart.GetDataSource();
					if (dataSource != null && !string.IsNullOrEmpty(view.OverrideSelectCommand) && dataSource is SPDataSource sPDataSource)
					{
						sPDataSource.SelectCommand = view.OverrideSelectCommand;
						sPDataSource.Scope = view.Scope;
						xsltListViewWebPart.HasOverrideSelectCommand = true;
					}
					if (flag5)
					{
						return RenderJsGridCSRHybrid(view, text2, xsltListViewWebPart);
					}
					if (flag4)
					{
						xsltListViewWebPart.ResolveQueryStringsToParameterValues();
						xsltListViewWebPart.EnsureJSonObject();
						return Serializer.Shared.SerializeToJson(xsltListViewWebPart.GridDataSerializer);
					}
					xsltListViewWebPart.PrepareAndPerformTransform();
					return xsltListViewWebPart._partContent;
				}
				text = RenderListData(text2, view);
			}
		}
		else
		{
			bool pbSharedList = false;
			bool pbThrottled = false;
			SPStringCallback sPStringCallback = new SPStringCallback();
			web.Request.RenderViewAsHtml(web.Url, InternalName, text3, text2, null, sPStringCallback, out pbSharedList, out pbThrottled);
			string text5 = null;
			if (renderEcb)
			{
				SPCustomActionElement.RenderECBItemsAsHtml(web, this);
			}
			if (string.IsNullOrEmpty(text5))
			{
				text = sPStringCallback.StringResult;
			}
			else
			{
				StringBuilder stringBuilder = new StringBuilder(sPStringCallback.StringResult.Length + text5.Length);
				stringBuilder.Append(sPStringCallback.StringResult);
				stringBuilder.Append(text5);
				text = stringBuilder.ToString();
			}
		}
		return text;
	}

	internal string RenderJsGridCSRHybrid(SPView view, string viewXml, XsltListViewWebPart xslWebPart)
	{
		string value = RenderListData(viewXml, view);
		xslWebPart.ResolveQueryStringsToParameterValues();
		xslWebPart.EnsureJSonObject();
		string value2 = Serializer.Shared.SerializeToJson(xslWebPart.GridDataSerializer);
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		dictionary.Add("CSRData", value);
		dictionary.Add("JSGridSchema", value2);
		Dictionary<string, string> o = dictionary;
		return Serializer.Shared.SerializeToJson(o);
	}

	internal XsltListViewWebPart InstantiateViewWithProperty(SPView view, SPWeb web, string viewXml)
	{
		XsltListViewWebPart xsltListViewWebPart = new XsltListViewWebPart();
		if (view != null && web != null && (view.AllUsersProperties != null || view.PerUserProperties != null))
		{
			XmlNamespaceManager xmlnsManager = new XmlNamespaceManager(WebPartNameTable.GlobalNameTable());
			SPWebPartManager sPWebPartManager = web.WebPartManager;
			if (sPWebPartManager == null)
			{
				sPWebPartManager = new SPWebPartManager();
			}
			Type type = xsltListViewWebPart.GetType();
			Guid webPartTypeID = SPWebPartReflectionHelper.GetWebPartTypeID(type);
			SPSerializationBinder serializationBinder = new SPSerializationBinder(sPWebPartManager);
			BinaryWebPartDeserializer binaryWebPartDeserializer = BinaryWebPartDeserializer.CreateBinaryDeserializer(sPWebPartManager, serializationBinder, xmlnsManager, webPartTypeID, type.Assembly.FullName, type.FullName, Guid.Empty, null, null, null, null, view.PerUserProperties, view.AllUsersProperties, view.WebPartIdProperty, null, null, type, web, null, BinaryWebPartDeserializerFlag.None);
			xsltListViewWebPart = (XsltListViewWebPart)binaryWebPartDeserializer.Deserialize();
			xsltListViewWebPart.InitializeCacheType(sPWebPartManager);
			xsltListViewWebPart.PartCacheUpdate(sPWebPartManager, view.PartCache, null);
		}
		xsltListViewWebPart.ListName = InternalName;
		xsltListViewWebPart.SPList = this;
		xsltListViewWebPart.XmlDefinition = viewXml;
		xsltListViewWebPart.view = view;
		if (view != null)
		{
			xsltListViewWebPart.StorageKeyInternal = view.ID;
		}
		if (PageImpressionManager != null)
		{
			xsltListViewWebPart.RegisterWebPartForLogging(PageImpressionManager);
		}
		return xsltListViewWebPart;
	}

	/// <summary>Returns a two-dimensional object that represents an array of field values in which data duplication within a specified field in the list is eliminated and each value returned is unique.</summary>
	/// <returns>Returns an <see cref="T:System.UInt32" /> An unsigned 32-bit integer that specifies the number of field values represented in the array.</returns>
	/// <param name="field">A <see cref="T:Microsoft.SharePoint.SPField" /> object that represents the field from which the duplicates are to be removed.</param>
	/// <param name="columnItems">A two-dimensional object array that is passed as an out parameter and that returns the values.</param>
	/// <exception cref="T:System.ArgumentNullException">Field is null.</exception>
	/// <exception cref="T:System.Exception">Can not get distinct values.Field Type is not text, number, currency, <see cref="T:System.DateTime" />, or <see cref="T:System.Boolean" />.</exception>
	[Obsolete("Use SPList.GetItems(SPQuery) instead.")]
	public uint GetDistinctFieldValues(SPField field, out object[,] columnItems)
	{
		uint num = 0u;
		columnItems = null;
		if (field == null)
		{
			throw new ArgumentNullException("field");
		}
		if (field.Type != SPFieldType.Text && field.Type != SPFieldType.Number && field.Type != SPFieldType.Currency && field.Type != SPFieldType.DateTime && field.Type != SPFieldType.Boolean)
		{
			throw new Exception(SPResource.GetString("CantGetDistinctValuesException"));
		}
		string text = string.Empty;
		string text2 = "<SELECT";
		string text3 = "</SELECT>";
		string value = "OPTION";
		string name = "Value";
		try
		{
			SPQuery sPQuery = new SPQuery();
			sPQuery.DatesInUtc = true;
			sPQuery.ViewXml = "<View><Query></Query><ViewFields><FieldRef Name='" + SPHttpUtility.HtmlEncode(field.InternalName) + "'/></ViewFields><RowLimit>1</RowLimit><ViewHeader><Fields><Field/></Fields></ViewHeader><ViewBody/><ViewFooter/><ViewEmpty><Fields><Field/></Fields></ViewEmpty></View>";
			SPWeb parentWeb = ParentWeb;
			parentWeb.Request.SetVar(parentWeb.Url, "Filter", "1");
			parentWeb.Request.SetVar(parentWeb.Url, "FilterOnly", "1");
			text = RenderAsHtml(sPQuery);
		}
		catch (SPException)
		{
		}
		int num2 = text.IndexOf(text2, StringComparison.Ordinal);
		int num3 = text.IndexOf(text3, num2 + text2.Length, StringComparison.Ordinal);
		if (num2 > -1 && num3 > num2)
		{
			List<string> list = new List<string>();
			string text4 = text.Substring(num2, num3 + text3.Length - num2);
			text4 = text4.Replace("SELECTED", "");
			using (StringReader input = new StringReader(text4))
			{
				using XmlTextReader xmlTextReader = new XmlTextReader(input);
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				string text5 = string.Empty;
				xmlTextReader.Normalization = true;
				while (xmlTextReader.Read())
				{
					switch (xmlTextReader.NodeType)
					{
					case XmlNodeType.Element:
						if (xmlTextReader.LocalName.Equals(value))
						{
							text5 = xmlTextReader.GetAttribute(name);
						}
						break;
					case XmlNodeType.Text:
						xmlTextReader.ReadContentAsString();
						if (!string.IsNullOrEmpty(text5))
						{
							list.Add(text5);
						}
						text5 = null;
						break;
					}
				}
			}
			num = (uint)list.Count;
			columnItems = new object[1, num];
			int num4 = 0;
			foreach (string item in list)
			{
				columnItems[0, num4] = item;
				num4++;
			}
		}
		return num;
	}

	/// <summary>Saves the list as a template in the list template gallery and includes the option of saving with or without the data that is contained in the current list.</summary>
	/// <param name="strFileName">A string that contains the file name for the list template with an .stp extension.</param>
	/// <param name="strName">A string that contains the title for the list template.</param>
	/// <param name="strDescription">A string that contains the description for the list template.</param>
	/// <param name="bSaveData">true to save the data of the original list along with the list template; otherwise, false.</param>
	public void SaveAsTemplate(string strFileName, string strName, string strDescription, bool bSaveData)
	{
		try
		{
			ULS.SendTraceTag(3536675u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPList.SaveAsTemplate: begin");
			if (HasExternalDataSource)
			{
				SPExternalList.ThrowNotSupportedExceptionForMethod("SaveAsTemplate", GetType());
			}
			try
			{
				SPWeb parentWeb = ParentWeb;
				if (SPMeeting.IsMeetingWorkspaceWeb(parentWeb))
				{
					parentWeb.MeetingInformation.InitInstanceInfo();
				}
				SPRequest request = parentWeb.Request;
				string url = parentWeb.Url;
				string internalName = InternalName;
				SPSecurity.SetListInHttpContext(HttpContext.Current, InternalName);
				if (!Microsoft.SharePoint.Utilities.SPUtility.StsEndsWith(strFileName, ".stp"))
				{
					strFileName += ".stp";
				}
				request.SaveListAsTemplate(url, internalName, strFileName, strName, strDescription, bSaveData);
				ULS.SendTraceTag(3536704u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPList.SaveAsTemplate: success");
			}
			catch (Exception ex)
			{
				SPGlobal.HandleException(ex);
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(3536705u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPList.SaveAsTemplate: fail. {0}", ex2);
			throw;
		}
	}

	private SPListItemCollection GetItemsForDataTable(SPQuery query, SPListGetDataTableOptions flags)
	{
		query.ViewFieldsOnly = true;
		query.ConsiderManagedPipe = true;
		query.DataTableOptions = flags;
		return GetItems(query);
	}

	private void UpdateDirectoryManagementService(string oldAlias, string newAlias)
	{
		if (oldAlias == newAlias && !m_ForceUpdateDms)
		{
			return;
		}
		SPIncomingEmailService value = SPFarm.Local.Services.GetValue<SPIncomingEmailService>("");
		SPDirectoryManagementProxy directoryManagementService = value.DirectoryManagementService;
		if (oldAlias != null)
		{
			RequestStatus requestStatus;
			try
			{
				using (SecurityContext.RevertToSelf())
				{
					requestStatus = directoryManagementService.DeleteContact(oldAlias, ParentWeb.CurrentUser.LoginName);
				}
			}
			catch
			{
				throw;
			}
			if (requestStatus != RequestStatus.Success && RequestStatus.PendingApproval != requestStatus && RequestStatus.ObjectNotFound != requestStatus)
			{
				ULS.SendTraceTag(1860692u, ULSCat.msoulscat_WSS_Email, ULSTraceLevel.High, "Unexpected RequestStatus received from the directory service when deleting alias: {1}. Status: {0}", requestStatus, oldAlias);
				throw new SPException();
			}
		}
		if (newAlias == null)
		{
			return;
		}
		RequestStatus requestStatus2;
		try
		{
			using (SecurityContext.RevertToSelf())
			{
				ContactFlags flags = (value.DLsRequireAuthenticatedSenders ? ContactFlags.OnlyAllowAuthenticatedEmail : ContactFlags.None);
				string text = ParentWeb.Site.WebApplication.IncomingEmailServerAddress;
				if (string.IsNullOrEmpty(text))
				{
					text = value.ServerAddress;
				}
				string text2 = ParentWeb.Title;
				string text3 = Title;
				if (text2.Length > 64)
				{
					text2 = text2.Substring(0, 64);
				}
				if (text3.Length > 64)
				{
					text3 = text3.Substring(0, 64);
				}
				requestStatus2 = directoryManagementService.CreateContact(newAlias, text2, text3, newAlias + "@" + text, flags, ParentWeb.CurrentUser.LoginName);
			}
		}
		catch
		{
			throw;
		}
		if (RequestStatus.DuplicateAlias == requestStatus2)
		{
			throw new SPException(SPResource.GetString("EmailAliasInUse"));
		}
		if (requestStatus2 != RequestStatus.Success && RequestStatus.PendingApproval != requestStatus2)
		{
			ULS.SendTraceTag(1860693u, ULSCat.msoulscat_WSS_Email, ULSTraceLevel.High, "Unexpected RequestStatus received from the directory service when creating new alias: {1}. Status: {0}", requestStatus2, newAlias);
			throw new SPException();
		}
	}

	[ClientCallableMethod]
	internal int ReserveListItemId()
	{
		uint pdwFirstReservedItemId = 0u;
		SPWeb parentWeb = ParentWeb;
		SPSecurity.SetListInHttpContext(HttpContext.Current, InternalName);
		parentWeb.Request.ReserveItemIdsForWorkflow(parentWeb.Url, InternalName, 1, out pdwFirstReservedItemId);
		return (int)pdwFirstReservedItemId;
	}

	internal void RefreshEmailAlias()
	{
		EmailAlias = EmailAlias;
		m_ForceUpdateDms = true;
	}

	private void TraceListOperation(string operation, bool recordStack)
	{
		ULSTraceLevel level = ULSTraceLevel.Verbose;
		ULSCat msoulscat_WSS_General = ULSCat.msoulscat_WSS_General;
		if (ULS.ShouldTrace(msoulscat_WSS_General, level))
		{
			string text = string.Empty;
			if (recordStack)
			{
				text = Microsoft.SharePoint.Utilities.SPUtility.StackTraceString(1);
			}
			ULS.SendTraceTag(959802230u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Executing list operation ({0}) on list id {1}, version@{2} :\n{3}", operation, InternalName, Version, text);
		}
	}

	/// <summary>Updates the database with changes that are made to the list.</summary>
	[ClientCallableExceptionConstraint(FixedId = "c", ErrorCode = -2130575342, Condition = "List with this title already exists.", ErrorType = typeof(SPException))]
	[ClientCallableExceptionConstraint(FixedId = "formula1", ErrorCode = -2130575273, Condition = "Data validation criteria in the ValidataionFormula property is not supported.", ErrorType = typeof(SPException))]
	[ClientCallableExceptionConstraint(FixedId = "versionmismatch", ErrorCode = -2130575305, Condition = "Current version of the list is older than one in the database.", ErrorType = typeof(SPException))]
	[ClientCallable]
	public void Update()
	{
		Update(bFromMigration: false);
	}

	/// <summary>Updates the database with changes that are made to the list, optionally including changes that result from data migration.</summary>
	/// <param name="bFromMigration">true to include changes that result from data migration; otherwise, false.</param>
	public void Update(bool bFromMigration)
	{
		SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.Set");
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("ListUpdate", TaggingUtilities.ReserveTag(4248661u), TaggingUtilities.ReserveTag(4248662u), TaggingUtilities.ReserveTag(4536030u), PCID.SPListUpdateStart, PCID.SPListUpdateSuccess);
		try
		{
			if (m_bSendToLocationSet)
			{
				m_ListAttributesDict["SendToLocationName"] = m_SendToLocationName;
				m_ListAttributesDict["SendToLocationUrl"] = m_SendToLocationUrl;
			}
			if (m_EmailAliasUpdated)
			{
				SPIncomingEmailService value = SPFarm.Local.Services.GetValue<SPIncomingEmailService>("");
				bool useDirectoryManagementService = value.UseDirectoryManagementService;
				if (useDirectoryManagementService)
				{
					UpdateDirectoryManagementService(m_OldEmailAlias, EmailAlias);
				}
				try
				{
					SPEmailMap sPEmailMap = new SPEmailMap();
					if (EmailAlias == null)
					{
						sPEmailMap.DeleteAliasForList(this);
					}
					else
					{
						sPEmailMap.AssignAlias(EmailAlias, this);
					}
				}
				catch (Exception ex)
				{
					if (useDirectoryManagementService)
					{
						UpdateDirectoryManagementService(EmailAlias, m_OldEmailAlias);
					}
					if (!SilentlyIgnoreUnavailableEmailAliases)
					{
						throw;
					}
					m_arrListProps[29u, m_iRow] = string.Empty;
					m_ListAttributesDict["EmailAlias"] = string.Empty;
					ULS.SendTraceTag(946433640u, ULSCat.msoulscat_WSS_Email, ULSTraceLevel.Verbose, "The e-mail alias {0} could not be added to the list with URL {1}.  The error was: {2}", EmailAlias, RootFolderUrl, ex.Message);
				}
			}
			EnsurePropsFresh();
			SPWeb parentWeb = ParentWeb;
			SPRequest request = parentWeb.Request;
			string url = parentWeb.Url;
			request.ClearAllVars(url);
			IDictionaryEnumerator enumerator = m_ListAttributesDict.GetEnumerator();
			while (enumerator.MoveNext())
			{
				request.SetVar(url, enumerator.Key.ToString(), (enumerator.Value == null) ? null : enumerator.Value.ToString());
			}
			string bstrValue = m_arrListProps[14u, m_iRow].ToString();
			request.SetVar(url, "owshiddenversion", bstrValue);
			SPSecurity.SetListInHttpContext(HttpContext.Current, InternalName);
			if (m_TitleResource != null)
			{
				m_TitleResource.Update();
			}
			if (m_DescriptionResource != null)
			{
				m_DescriptionResource.Update();
			}
			TraceListOperation("Update", recordStack: true);
			request.SetListProps(url, InternalName, bFromMigration);
			m_ListAttributesDict.Clear();
			DirtyProps();
			if (m_EmailAliasUpdated && !string.IsNullOrEmpty(EmailAlias))
			{
				SPEmailHandler.GetHandler(this)?.EnsureFields();
			}
			m_EmailAliasUpdated = false;
			m_OldEmailAlias = null;
			m_ForceUpdateDms = false;
			if (m_bMiscPropsDirty || m_rootFolder != null)
			{
				SPFolder rootFolder = RootFolder;
				if (m_bAlertTemplateIdDirty)
				{
					rootFolder.Properties["vti_AlertTemplateName"] = m_strAlertTemplateName;
				}
				if (m_bSmsAlertTemplateIdDirty)
				{
					rootFolder.Properties["vti_SmsAlertTemplateName"] = m_strSmsAlertTemplateName;
				}
				rootFolder.Update();
				m_bMiscPropsDirty = false;
				m_bAlertTemplateIdDirty = false;
			}
			if (m_bSelectorsDirty)
			{
				UpdateEventListDefaultContentType();
				RootFolder.Update();
				m_bSelectorsDirty = false;
			}
			sPReliabilityMonitor.Success();
		}
		catch (Exception ex2)
		{
			if (ex2 is SPException)
			{
				SPException ex3 = ex2 as SPException;
				switch (ex3.ErrorCode)
				{
				case -2130575305:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(4536026u), ex2);
					break;
				case -2130575342:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(4536027u), ex2);
					break;
				case -2147023080:
				case -2130575282:
				case -2130245277:
				case -2130239147:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(4536028u), ex2);
					break;
				case -2130575258:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(4845983u), ex2);
					break;
				case -2130575273:
				case -2130575272:
				case -2130575271:
				case -2130575270:
				case -2130575199:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5615884u), ex2);
					break;
				case -2130575309:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6112515u), ex2);
					break;
				case -2130239206:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8235168u), ex2);
					break;
				}
				if (!string.IsNullOrWhiteSpace(ex3.Message) && ex3.Message.Equals(SPResource.GetString("EmailAliasInUse"), StringComparison.CurrentCulture))
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6112516u), ex2);
				}
			}
			else if (ex2 is UnauthorizedAccessException)
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(4536029u), ex2);
			}
			sPReliabilityMonitor.UnexpectedFailure(ex2);
			throw;
		}
	}

	/// <summary>Returns a view of the list based on the specified GUID.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPView" /> object that represents the view.</returns>
	/// <param name="viewGuid">The GUID that identifies the view.</param>
	[ClientCallableMethod(OperationType = OperationType.Read, CacheReturnValue = true)]
	public SPView GetView(Guid viewGuid)
	{
		SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.Views.Items.Id.Guid.Get");
		SPViewCollection views = Views;
		if (viewGuid != Guid.Empty)
		{
			return views[viewGuid];
		}
		return views.DefaultView;
	}

	internal SPView TryGetView(Guid viewGuid)
	{
		SPViewCollection views = Views;
		if (viewGuid != Guid.Empty)
		{
			return views.TryGetById(viewGuid);
		}
		return views.DefaultView;
	}

	internal SPView GetView(string viewGuid)
	{
		if (viewGuid != null && viewGuid != "")
		{
			return GetView(new Guid(viewGuid));
		}
		return GetView(Guid.Empty);
	}

	/// <summary>Returns the view object that is associated with the specified base view identifier. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPView" /> object that represents the specified view.</returns>
	/// <param name="baseViewId">An integer value that is the identifier for the base view of the list.  </param>
	public SPView GetUncustomizedViewByBaseViewId(int baseViewId)
	{
		SPWeb parentWeb = ParentWeb;
		parentWeb.Request.GetUncustomizedViewByBaseViewId(parentWeb.Url, InternalName, baseViewId, out var pbstrXml);
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(pbstrXml)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		return new SPView(Views, xmlDocument);
	}

	/// <summary>Returns the default view of list data that is used by the specified content type.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPView" /> object that represents the view.</returns>
	/// <param name="id">An <see cref="T:Microsoft.SharePoint.SPContentTypeId" /> value that represents the content type identifier.</param>
	public SPView GetDefaultViewForContentType(SPContentTypeId id)
	{
		return Views.GetDefaultViewForContentType(id);
	}

	/// <summary>Returns properties of the uncustomized views of the list, including the GUID, the type, the display name, the URL, and the ID of the base view. </summary>
	/// <returns>A string that contains a Collaborative Application Markup Language fragment that specifies the properties.</returns>
	public string GetPropertiesXmlForUncustomizedViews()
	{
		SPWeb parentWeb = ParentWeb;
		parentWeb.Request.GetPropertiesXmlForUncustomizedViews(parentWeb.Url, InternalName, out var pbstrXml);
		return pbstrXml;
	}

	internal List<SPView> GetUncustomizedViewsMinimal()
	{
		List<SPView> list = new List<SPView>();
		string propertiesXmlForUncustomizedViews = GetPropertiesXmlForUncustomizedViews();
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(propertiesXmlForUncustomizedViews)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		XmlNodeList childNodes = xmlDocument.FirstChild.ChildNodes;
		foreach (XmlNode item in childNodes)
		{
			XmlDocument xmlDocument2 = new XmlDocument();
			using (XmlTextReader xmlTextReader2 = new XmlTextReader(new StringReader(item.OuterXml)))
			{
				xmlTextReader2.DtdProcessing = DtdProcessing.Prohibit;
				xmlDocument2.Load(xmlTextReader2);
			}
			list.Add(new SPView(Views, xmlDocument2));
		}
		return list;
	}

	/// <summary>Adds a workflow association to the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWorkflowAssociation" /> object that represents the workflow.  </returns>
	/// <param name="workflowAssociation">An <see cref="T:Microsoft.SharePoint.SPWorkflowAssociation" /> object that represents the workflow.  </param>
	[Obsolete("Use WorkflowAssociations.Add() instead")]
	public SPWorkflowAssociation AddWorkflowAssociation(SPWorkflowAssociation workflowAssociation)
	{
		if (SPWorkflowManager.IsLegacyWorkflowDisabled(ParentWeb.Site))
		{
			throw new ArgumentException(SPResource.GetString("AssociateWorkflowTemplateDisabled"));
		}
		if (workflowAssociation == null)
		{
			throw new ArgumentNullException();
		}
		if (string.IsNullOrEmpty(workflowAssociation.Name) || (string.IsNullOrEmpty(workflowAssociation.TaskListTitle) && workflowAssociation.TaskListId == Guid.Empty) || (string.IsNullOrEmpty(workflowAssociation.HistoryListTitle) && workflowAssociation.HistoryListId == Guid.Empty))
		{
			throw new ArgumentException();
		}
		if (workflowAssociation.IsDeclarative && !ParentWeb.Site.UserDefinedWorkflowsEnabled)
		{
			throw new ArgumentException(SPResource.GetString("AssociateWorkflowTemplateDisabled"));
		}
		if ((workflowAssociation.HistoryListId != Guid.Empty && Lists.GetListById(workflowAssociation.HistoryListId, bThrowException: false) == null) || (workflowAssociation.TaskListId != Guid.Empty && Lists.GetListById(workflowAssociation.TaskListId, bThrowException: false) == null))
		{
			throw new ArgumentException(SPResource.GetString("WorkflowAssociationListNotInWeb"));
		}
		SPWorkflowAssociation result = WorkflowAssociations.Add(workflowAssociation);
		Lists.SetListsStateAsDirty();
		return result;
	}

	/// <summary>Removes the specified workflow association from the list.  </summary>
	/// <param name="workflowAssociation">An <see cref="T:Microsoft.SharePoint.SPWorkflowAssociation" /> object that represents the workflow association.    </param>
	[Obsolete("Use WorkflowAssociations.Remove() instead")]
	public void RemoveWorkflowAssociation(SPWorkflowAssociation workflowAssociation)
	{
		DeleteWorkflowStatusColumn(workflowAssociation);
		WorkflowAssociations.Remove(workflowAssociation.Id);
		Lists.SetListsStateAsDirty();
	}

	/// <summary>Updates the specified workflow assocation.  </summary>
	/// <param name="workflowAssociation">An <see cref="T:Microsoft.SharePoint.SPWorkflowAssociation" /> object that represents a workflow.  </param>
	[Obsolete("Use WorkflowAssociations.Update() instead")]
	public void UpdateWorkflowAssociation(SPWorkflowAssociation workflowAssociation)
	{
		WorkflowAssociations.Update(workflowAssociation);
		Lists.SetListsStateAsDirty();
	}

	internal string CreateWorkflowStatusColumn(SPWorkflowAssociation wa)
	{
		if (wa.StatusColumn)
		{
			return CreateWorkflowStatusColumn(wa.Name, wa.BaseTemplate);
		}
		return null;
	}

	internal string CreateWorkflowStatusColumn(string name, SPWorkflowTemplate workflowTemplate)
	{
		string text = null;
		if (DefaultView != null && DefaultView.GetLookupFieldCount() >= ParentWeb.Site.WebApplication.MaxQueryLookupFields)
		{
			return "ows_";
		}
		StringCollection statusChoices = workflowTemplate.GetStatusChoices(ParentWeb);
		text = Fields.Add(name, SPFieldType.WorkflowStatus, bRequired: false, bCompactName: true, statusChoices);
		string statusUrl = workflowTemplate.StatusUrl;
		SPFieldWorkflowStatus sPFieldWorkflowStatus = Fields.GetFieldByInternalName(text) as SPFieldWorkflowStatus;
		sPFieldWorkflowStatus.Init(statusUrl, null);
		sPFieldWorkflowStatus.Update();
		return text;
	}

	internal void DeleteWorkflowStatusColumn(SPWorkflowAssociation wa)
	{
		try
		{
			if (wa.InternalNameStatusField == null)
			{
				return;
			}
			bool flag = false;
			foreach (SPWorkflowAssociation workflowAssociation in WorkflowAssociations)
			{
				if (!(workflowAssociation.Id == wa.Id) && string.CompareOrdinal(workflowAssociation.InternalNameStatusField, wa.InternalNameStatusField) == 0)
				{
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				string internalNameStatusField = wa.InternalNameStatusField;
				SPField fieldByInternalName = Fields.GetFieldByInternalName(internalNameStatusField);
				fieldByInternalName.ReadOnlyField = false;
				fieldByInternalName.Update();
				Fields.Delete(internalNameStatusField);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(913585781u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Could not delete workflow status column: {0} ", ex.Message);
		}
	}

	internal void PrepForWorkflowTemplate(SPWorkflowTemplate wt)
	{
		if (BaseTemplate != SPListTemplateType.Tasks)
		{
			throw new ArgumentException(SPResource.GetString("NonTaskListForWorkflow"));
		}
		bool flag = false;
		bool flag2 = ContentTypes.ContainsDescendantOf(SPBuiltInContentTypeId.WorkflowTask);
		SPContentTypeId[] taskListContentTypeIds = wt.TaskListContentTypeIds;
		for (int i = 0; i < taskListContentTypeIds.Length; i++)
		{
			SPContentTypeId sPContentTypeId = taskListContentTypeIds[i];
			if (ContentTypes.ContainsImmediateChildOf(sPContentTypeId))
			{
				continue;
			}
			SPContentType sPContentType = ParentWeb.AvailableContentTypes[sPContentTypeId];
			if (sPContentType == null)
			{
				throw new ArgumentException(SPResource.GetString("RequestedWorkflowTaskContentTypeNotFound"));
			}
			if (!sPContentTypeId.IsChildOf(SPBuiltInContentTypeId.WorkflowTask))
			{
				throw new ArgumentException(SPResource.GetString("NonWorkflowTaskUsedForWorkflow"));
			}
			if (!flag2 || (sPContentType.List == null && !ContentTypes.ContainsImmediateChildOf(sPContentType.Id)) || (sPContentType.List != null && ContentTypes[sPContentType.Id] == null))
			{
				if (ContentTypes[sPContentType.Name] != null)
				{
					sPContentType = new SPContentType(sPContentTypeId, ContentTypes, sPContentType.Name + wt.Id.ToString());
				}
				ContentTypes.Add(sPContentType);
				flag = true;
			}
		}
		if (!flag2)
		{
			SPView defaultView = Views.DefaultView;
			SPFieldCollection sPFieldCollection = ParentWeb.AvailableContentTypes[wt.TaskListContentTypeId]?.Fields;
			if (sPFieldCollection != null && defaultView != null && !defaultView.ReadOnlyView)
			{
				defaultView.ViewFields.Add(sPFieldCollection[SPBuiltInFieldId.WorkflowLink]);
				defaultView.ViewFields.Add(sPFieldCollection[SPBuiltInFieldId.WorkflowOutcome]);
				defaultView.Update();
			}
			EnableAssignToEmail = true;
			EnableVersioning = true;
			flag = true;
		}
		if (FieldIndexes.GetFieldIndexById(SPBuiltInFieldId.GUID, bThrowException: false) == null)
		{
			FieldIndexes.Add(Fields[SPBuiltInFieldId.GUID]);
			flag = true;
		}
		if (FieldIndexes.GetFieldIndexById(SPBuiltInFieldId.WorkflowInstanceID, bThrowException: false) == null)
		{
			FieldIndexes.Add(Fields[SPBuiltInFieldId.WorkflowInstanceID]);
			flag = true;
		}
		if (flag)
		{
			Update();
		}
	}

	internal bool IsTaskBasedList()
	{
		if (BaseTemplate != SPListTemplateType.Tasks && BaseTemplate != SPListTemplateType.GanttTasks)
		{
			return BaseTemplate == SPListTemplateType.TasksWithTimelineAndHierarchy;
		}
		return true;
	}

	internal void PrepForWorkflow(SPContentType ct)
	{
		if (BaseTemplate != SPListTemplateType.Tasks)
		{
			throw new ArgumentException(SPResource.GetString("NonTaskListForWorkflow"));
		}
		if (ct == null)
		{
			throw new ArgumentNullException();
		}
		if (!ct.Id.IsChildOf(SPBuiltInContentTypeId.WorkflowTask))
		{
			throw new ArgumentException(SPResource.GetString("NonWorkflowTaskUsedForWorkflow"));
		}
		SPContentTypeCollection contentTypes = ContentTypes;
		bool flag = contentTypes.ContainsDescendantOf(SPBuiltInContentTypeId.WorkflowTask);
		if (!flag || (ct.List == null && !contentTypes.ContainsImmediateChildOf(ct.Id)) || (ct.List != null && contentTypes[ct.Id] == null))
		{
			contentTypes.Add(ct);
		}
		if (!flag)
		{
			SPView defaultView = Views.DefaultView;
			SPFieldCollection fields = ct.Fields;
			if (defaultView != null && !defaultView.ReadOnlyView)
			{
				defaultView.ViewFields.Add(fields[SPBuiltInFieldId.WorkflowLink]);
				defaultView.ViewFields.Add(fields[SPBuiltInFieldId.WorkflowOutcome]);
				defaultView.Update();
			}
			EnableAssignToEmail = true;
			EnableVersioning = true;
			Update();
		}
	}

	internal void ShowWorkflowStatusField(SPWorkflowAssociation wa, int itemId)
	{
		ShowHideWorkflowStatusField(wa, itemId, bShow: true);
	}

	internal void ShowWorkflowStatusFieldElev(SPWorkflowAssociation waElev)
	{
		ShowHideWorkflowStatusFieldElev(waElev, bShow: true);
	}

	private void ShowHideWorkflowStatusField(SPWorkflowAssociation wa, int itemId, bool bShow)
	{
		try
		{
			if ((bShow && wa.StatusColumnShown) || !wa.StatusColumn)
			{
				return;
			}
			SPView sPView = ((BaseType != SPBaseType.Survey) ? DefaultView : Views.GetViewByBaseViewId("2"));
			if (sPView == null || sPView.ReadOnlyView || sPView.ViewFields.Exists(wa.InternalNameStatusField) == bShow)
			{
				return;
			}
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(ParentWeb.Site.ID);
				sPSite.AllowUnsafeUpdates = true;
				using SPWeb sPWeb = sPSite.OpenWeb(ParentWeb.ID);
				sPWeb.AllowUnsafeUpdates = true;
				lock (SPWorkflowManager.LockObjects.ObjForString("ShowHideWorkflowStatus" + ID.ToString()))
				{
					SPList sPList = sPWeb.Lists[ID];
					sPList.ShowHideWorkflowStatusFieldElev(wa.InternalNameStatusField, null, wa.Id, itemId, bShow, bCheckedNoOp: false);
				}
			});
		}
		catch
		{
		}
	}

	private void ShowHideWorkflowStatusFieldElev(SPWorkflowAssociation waElev, bool bShow)
	{
		try
		{
			if ((!bShow || !waElev.StatusColumnShown) && waElev.StatusColumn)
			{
				ShowHideWorkflowStatusFieldElev(waElev.InternalNameStatusField, waElev, Guid.Empty, -1, bShow, bCheckedNoOp: false);
			}
		}
		catch
		{
		}
	}

	private void ShowHideWorkflowStatusFieldElev(string strInternalNameStatusField, SPWorkflowAssociation waElev, Guid associationId, int itemId, bool bShow, bool bCheckedNoOp)
	{
		if (string.IsNullOrEmpty(strInternalNameStatusField) || (bShow && waElev == null && (associationId == Guid.Empty || itemId < 0)))
		{
			return;
		}
		SPView sPView = ((BaseType != SPBaseType.Survey) ? DefaultView : Views.GetViewByBaseViewId("2"));
		if (sPView == null || sPView.ReadOnlyView || (!bCheckedNoOp && sPView.ViewFields.Exists(waElev.InternalNameStatusField) == bShow))
		{
			return;
		}
		bool catchAccessDeniedException = SPSecurity.CatchAccessDeniedException;
		try
		{
			SPSecurity.CatchAccessDeniedException = false;
			if (bShow)
			{
				sPView.ViewFields.Add(strInternalNameStatusField);
				if (waElev == null)
				{
					waElev = SPWorkflowAssociationCollection.GetAssociationForListItemById(GetItemById(itemId), associationId);
				}
				else if (waElev.IsReadOnly)
				{
					waElev = SPWorkflowAssociationCollection.RefreshAssociationForListItem(GetItemById(itemId), waElev);
				}
				waElev.StatusColumnShown = true;
				waElev.Update();
			}
			else
			{
				sPView.ViewFields.Delete(strInternalNameStatusField);
			}
			sPView.Update();
		}
		catch (SPException)
		{
			DirtyProps();
		}
		catch (UnauthorizedAccessException)
		{
			DirtyProps();
		}
		finally
		{
			SPSecurity.CatchAccessDeniedException = catchAccessDeniedException;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="w"></param>
	protected internal virtual void SetAttributesForPropertiesXML(XmlTextWriter w)
	{
		w.WriteAttributeString("AllowDeletion", AllowDeletion.ToString());
		w.WriteAttributeString("AllowMultiResponses", AllowMultiResponses.ToString());
		w.WriteAttributeString("EnableAttachments", EnableAttachments.ToString());
		w.WriteAttributeString("EnableModeration", EnableModeration.ToString());
		w.WriteAttributeString("EnableVersioning", EnableVersioning.ToString());
		w.WriteAttributeString("HasExternalDataSource", HasExternalDataSource.ToString(CultureInfo.InvariantCulture));
		w.WriteAttributeString("Hidden", Hidden.ToString());
		w.WriteAttributeString("MultipleDataList", MultipleDataList.ToString());
		w.WriteAttributeString("Ordered", Ordered.ToString());
		w.WriteAttributeString("ShowUser", ShowUser.ToString());
		w.WriteAttributeString("EnablePeopleSelector", EnablePeopleSelector.ToString());
		w.WriteAttributeString("EnableResourceSelector", EnableResourceSelector.ToString());
		w.WriteAttributeString("EnableMinorVersion", EnableMinorVersions.ToString());
		w.WriteAttributeString("RequireCheckout", ForceCheckout.ToString());
		w.WriteAttributeString("ThrottleListOperations", IsThrottled.ToString());
		w.WriteAttributeString("ExcludeFromOfflineClient", EffectiveExcludeFromOfflineClient.ToString());
		w.WriteAttributeString("CanOpenFileAsync", CanOpenFileAsync.ToString());
		w.WriteAttributeString("EnableFolderCreation", EnableFolderCreation.ToString());
		w.WriteAttributeString("IrmEnabled", IrmEnabled.ToString());
		w.WriteAttributeString("IrmSyncable", IrmEnabled.ToString());
		w.WriteAttributeString("IsApplicationList", IsApplicationList.ToString());
		w.WriteAttributeString("PreserveEmptyValues", ((Flags & 0x800000000000L) != 0).ToString());
		w.WriteAttributeString("StrictTypeCoercion", ((Flags & 0x100000000000000L) != 0).ToString());
		w.WriteAttributeString("EnforceDataValidation", EnforceDataValidation.ToString());
		w.WriteAttributeString("MaxItemsPerThrottledOperation", ParentWeb.Site.WebApplication.MaxItemsPerThrottledOperation.ToString(CultureInfo.InvariantCulture));
	}

	private void WriteValidationPropertiesXml(XmlTextWriter w)
	{
		string validationFormulaWithFieldInternalNames = ValidationFormulaWithFieldInternalNames;
		string validationMessage = ValidationMessage;
		if (!string.IsNullOrEmpty(validationFormulaWithFieldInternalNames) || !string.IsNullOrEmpty(validationMessage))
		{
			w.WriteStartElement("Validation");
			if (!string.IsNullOrEmpty(validationMessage))
			{
				w.WriteAttributeString("Message", validationMessage);
			}
			if (!string.IsNullOrEmpty(validationFormulaWithFieldInternalNames))
			{
				w.WriteString(validationFormulaWithFieldInternalNames);
			}
			w.WriteEndElement();
			if (!string.IsNullOrEmpty(validationFormulaWithFieldInternalNames))
			{
				w.WriteStartElement("ValidationDisplayNames");
				w.WriteString(validationFormulaWithFieldInternalNames);
				w.WriteEndElement();
			}
		}
	}

	private Guid DeleteCore(DeleteOp deleteOp)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("ListDelete", TaggingUtilities.ReserveTag(4248664u), TaggingUtilities.ReserveTag(4248665u), TaggingUtilities.ReserveTag(4536064u));
		try
		{
			SPWeb parentWeb = ParentWeb;
			parentWeb.Request.DeleteList(parentWeb.Url, InternalName, (uint)deleteOp, out var pgDeleteTransactionId);
			m_Lists.SetListsStateAsDirty();
			sPReliabilityMonitor.Success();
			return pgDeleteTransactionId;
		}
		catch (Exception ex)
		{
			if (ex is SPException)
			{
				SPException ex2 = ex as SPException;
				if (ex2 is SPQueryThrottledException)
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(4536031u), ex);
				}
				else
				{
					switch (ex2.ErrorCode)
					{
					case -2147016498:
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(4536032u), ex);
						break;
					case -2130575299:
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(4536033u), ex);
						break;
					case -2130575157:
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(4536034u), ex);
						break;
					}
				}
			}
			else if (ex is UnauthorizedAccessException)
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(4536035u), ex);
			}
			sPReliabilityMonitor.UnexpectedFailure(ex);
			throw;
		}
	}

	/// <summary>Deletes the list.  </summary>
	[ClientCallableExceptionConstraint(FixedId = "a", ErrorCode = -2130575157, Condition = "This list cannot be deleted because it has related lists with relationship behavior constraints.", ErrorType = typeof(SPException))]
	[ClientCallableExceptionConstraint(FixedId = "listnotdeletable", ErrorCode = -2147016498, Condition = "The list can not be deleted.", ErrorType = typeof(SPException))]
	[ClientCallableExceptionConstraint(FixedId = "listuniquenotdeletable", ErrorCode = -2130575299, Condition = "The list can not be deleted.", ErrorType = typeof(SPException))]
	[ClientCallableMethod(Name = "DeleteObject", RemoveThisObjectFromParentCollection = true)]
	public void Delete()
	{
		SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.Remove");
		DeleteCore(DeleteOp.Delete);
	}

	/// <summary>Recycles the list and returns the list's globally unique identifier (GUID).</summary>
	/// <returns>A System.Guid object that identifies the list.</returns>
	[ClientCallableExceptionConstraint(FixedId = "a", ErrorCode = -2130575157, Condition = "This list cannot be deleted because it has related lists with relationship behavior constraints.", ErrorType = typeof(SPException))]
	[ClientCallableExceptionConstraint(FixedId = "listnotdeletable", ErrorCode = -2147016498, Condition = "The list can not be deleted.", ErrorType = typeof(SPException))]
	[ClientCallableExceptionConstraint(FixedId = "listuniquenotdeletable", ErrorCode = -2130575299, Condition = "The list can not be deleted.", ErrorType = typeof(SPException))]
	[ClientCallableMethod(RemoveThisObjectFromParentCollection = true)]
	public Guid Recycle()
	{
		SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.Close");
		return DeleteCore(DeleteOp.Recycle);
	}

	internal SPContentTypeCollection GetContentTypes(IList<Exception> exceptions)
	{
		if (m_ctcol == null)
		{
			m_ctcol = new SPContentTypeCollection(this, exceptions);
		}
		return m_ctcol;
	}

	/// <summary>Returns the content type identifier for the content type that is the direct child of the specified content type.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPContentTypeId" /> value that represents the identifier of the child content type.</returns>
	/// <param name="contentTypeId">An <see cref="T:Microsoft.SharePoint.SPContentTypeId" /> value that represents the content type identifier of the parent content type.  </param>
	public SPContentTypeId GetDirectChildContentType(SPContentTypeId contentTypeId)
	{
		SPContentTypeCollection contentTypes = ContentTypes;
		int generations = contentTypeId.Generations;
		foreach (SPContentType item in contentTypes)
		{
			SPContentTypeId id = item.Id;
			if (id.IsChildOf(contentTypeId) && id.Generations == generations + 1)
			{
				return id;
			}
		}
		throw new ArgumentException();
	}

	internal void ResetContentTypes()
	{
		m_ctcol = null;
	}

	/// <summary>Checks the properties of the list, and, if necessary, updates them to ensure that the most current settings are used.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected void EnsurePropsFresh()
	{
		if ((int)m_arrListProps[14u, m_iRow] == -1)
		{
			SPSecurity.SetListInHttpContext(HttpContext.Current, InternalName);
			SP2DSafeArrayWriter sP2DSafeArrayWriter = new SP2DSafeArrayWriter();
			uint num = 0u;
			int plRecycleBinCount = 0;
			m_Lists.Web.Request.GetListsWithCallback(m_Lists.Web.DefaultUrl, m_Lists.Web.ID, InternalName, (int)BaseType, -1, -1, m_Lists.m_dwGetListFlags, (uint)m_Lists.m_filterFlags, m_Lists.m_bPrefetchMetadata, m_Lists.m_bSecurityTrim, m_Lists.m_bGetSecurityData, m_Lists.m_bPrefetchRelatedFields, sP2DSafeArrayWriter, out plRecycleBinCount);
			_ = sP2DSafeArrayWriter.RowCount;
			num = (uint)sP2DSafeArrayWriter.ColumnCount;
			for (uint num2 = 0u; num2 < num; num2++)
			{
				m_arrListProps[num2, m_iRow] = sP2DSafeArrayWriter.ChunkedDataArray[(int)num2, 0];
			}
		}
	}

	private void EnsureListsPlusPropertiesFresh()
	{
		if (!m_FetchedListsPlusProps)
		{
			uint dwGetListFlags = m_Lists.m_dwGetListFlags;
			try
			{
				m_Lists.m_dwGetListFlags |= 32u;
				DirtyProps();
				EnsurePropsFresh();
				m_FetchedListsPlusProps = true;
			}
			finally
			{
				m_Lists.m_dwGetListFlags = dwGetListFlags;
			}
		}
	}

	internal void DirtyProps()
	{
		m_arrListProps[14u, m_iRow] = -1;
		m_Lists.Web.Request.ClearListCache();
	}

	/// <summary>Writes the RSS feeds from the list to the specified document stream.</summary>
	/// <param name="outputStream">A Stream object that represents the document stream.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public void WriteRssFeed(Stream outputStream)
	{
		WriteRssFeed(outputStream, -1);
	}

	internal void EnsureRssView()
	{
		StringCollection strCollViewFields = new StringCollection();
		if (Views.GetViewByDisplayName("RssView") == null)
		{
			Views.Add("RssView", strCollViewFields, string.Empty, 25u, bPaged: false, bMakeViewDefault: false);
		}
		SPView sPView = Views["RssView"];
		sPView.Hidden = true;
		SPViewFieldCollection viewFields = sPView.ViewFields;
		viewFields.DeleteAll();
		foreach (SPField field in Fields)
		{
			if (SPRssUtility.CanIncludeInDescription(field) && !SPRssUtility.IsAutomaticallyMapped(field) && field.Reorderable)
			{
				viewFields.Add(field);
			}
		}
		sPView.Update();
	}

	/// <summary>Checks the RSS settings of the list, and, if necessary, updates them to ensure that the most current settings are used.</summary>
	public void EnsureRssSettings()
	{
		string value = RssDefault.ListChannelTitle(ParentWeb, this);
		string value2 = RssDefault.ListChannelDescription(ParentWeb, this);
		string value3 = RssDefault.ImageUrl(ParentWeb);
		SPFolder rootFolder = RootFolder;
		Hashtable properties = rootFolder.Properties;
		string text = "vti_rss_";
		properties[text + "DisplayOnQuicklaunch"] = 0;
		properties[text + "DisplayRssIcon"] = 1;
		properties[text + "LimitDescriptionLength"] = RssDefault.LimitDescriptionLength;
		properties[text + "ChannelTitle"] = value;
		properties[text + "ChannelDescription"] = value2;
		properties[text + "ChannelImageUrl"] = value3;
		properties[text + "ItemLimit"] = (int)RssDefault.ItemLimit;
		properties[text + "DayLimit"] = (int)RssDefault.DayLimit;
		rootFolder.Update();
		EnsureRssView();
	}

	/// <summary>Writes the RSS feeds from the list that are associated with the specified meeting to the specified document stream.</summary>
	/// <param name="outputStream">A Stream object that represents the document stream.  </param>
	/// <param name="meetingInstanceId">An integer value that represents the meeting instance.  </param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public void WriteRssFeed(Stream outputStream, int meetingInstanceId)
	{
		WriteRssFeed(outputStream, meetingInstanceId, null);
	}

	/// <summary>Writes the RSS feeds from the list that are associated with the specified meeting and view to the specified document stream.</summary>
	/// <param name="outputStream">A Stream object that represents the document stream.  </param>
	/// <param name="meetingInstanceId">An integer value that represents the meeting instance.  </param>
	/// <param name="spView">An <see cref="T:Microsoft.SharePoint.SPView" /> object that represents the view.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public void WriteRssFeed(Stream outputStream, int meetingInstanceId, SPView spView)
	{
		new SPRssUtility().GenerateRssListFeed(this, outputStream, meetingInstanceId, spView);
	}

	/// <summary>Returns the first 1000 changes in the current change log for the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeCollection" /> object that represents the changes.</returns>
	public SPChangeCollection GetChanges()
	{
		return GetChanges(new SPChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true));
	}

	/// <summary>Returns a collection of changes starting from a particular point in the change log.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPChangeCollection" /> object that represents the changes that have occurred in the list since the date and time that are specified by the change token.</returns>
	/// <param name="changeToken">An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that specifies a starting date and time. An <see cref="T:Microsoft.SharePoint.SPException" /> exception is thrown if the token refers to a time before the start of the current change log. To start at the beginning of the change log, pass a null token.</param>
	public SPChangeCollection GetChanges(SPChangeToken changeToken)
	{
		SPChangeQuery sPChangeQuery = new SPChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true);
		sPChangeQuery.ChangeTokenStart = changeToken;
		return new SPChangeCollection(this, sPChangeQuery);
	}

	/// <summary>Returns a collection of changes logged over a specified period of time.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeCollection" /> object that represents the changes.</returns>
	/// <param name="changeToken">An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that specifies a starting date and time.</param>
	/// <param name="changeTokenEnd">An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that specifies an ending date and time.</param>
	public SPChangeCollection GetChanges(SPChangeToken changeToken, SPChangeToken changeTokenEnd)
	{
		return GetChanges(changeToken, changeTokenEnd, ignoreStartNotFoundError: false, 1000L);
	}

	internal SPChangeCollection GetChanges(SPChangeToken changeToken, SPChangeToken changeTokenEnd, bool ignoreStartNotFoundError, long fetchLimit)
	{
		SPChangeQuery sPChangeQuery = new SPChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true);
		sPChangeQuery.ChangeTokenStart = changeToken;
		sPChangeQuery.ChangeTokenEnd = changeTokenEnd;
		sPChangeQuery.IgnoreStartTokenNotFoundError = ignoreStartNotFoundError;
		sPChangeQuery.FetchLimit = fetchLimit;
		return new SPChangeCollection(this, sPChangeQuery);
	}

	/// <summary>Returns a collection of changes from the change log filtered by the specified query.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeCollection" /> object that represents the changes recorded for the list, filtered by the specified query. The maximum number of changes that can be returned in a single collection is 1000.</returns>
	/// <param name="query">An <see cref="T:Microsoft.SharePoint.SPChangeQuery" /> object that represents the query.</param>
	[ClientCallable]
	public SPChangeCollection GetChanges([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPChangeQuery query)
	{
		return new SPChangeCollection(this, query);
	}

	[ClientCallableMethod(Name = "GetListItemChangesSinceToken", CacheReturnValue = false, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	internal Stream GetListItemChangesSinceToken(SPChangeLogItemQuery query)
	{
		if (query == null)
		{
			throw new ArgumentNullException("query");
		}
		if (RESTfulOperationContext.Current != null && HttpContext.Current != null)
		{
			HttpContext.Current.Response.ContentType = "text/xml";
		}
		if (string.IsNullOrEmpty(query.Query))
		{
			query.Query = "<Query />";
		}
		if (string.IsNullOrEmpty(query.Contains))
		{
			query.Contains = "<Contains />";
		}
		if (string.IsNullOrEmpty(query.ViewFields))
		{
			query.ViewFields = "<ViewFields />";
		}
		if (string.IsNullOrEmpty(query.RowLimit))
		{
			query.RowLimit = "0";
		}
		SPListItemChangesHelper sPListItemChangesHelper = new SPListItemChangesHelper(HttpContext.Current, this, query.ViewName);
		SPChunkedStringBuffer listItemChangesSinceTokenCore = sPListItemChangesHelper.GetListItemChangesSinceTokenCore(ID.ToString(), query.ViewName, query.Query, query.ViewFields, query.RowLimit, query.QueryOptions, string.IsNullOrEmpty(query.ChangeToken) ? null : query.ChangeToken, query.Contains, null, null, useKnowledge: false);
		if (listItemChangesSinceTokenCore != null)
		{
			listItemChangesSinceTokenCore.Insert(0, "<?xml version=\"1.0\" encoding=\"utf-8\" ?><GetListItemChangesSinceTokenResult>");
			listItemChangesSinceTokenCore.Append("</GetListItemChangesSinceTokenResult>");
			return listItemChangesSinceTokenCore.CreateUTF8ReadonlyStream();
		}
		return null;
	}

	internal SPBasePermissions GetEffectiveBasePermissions(bool includeExternalDataSourcePerms)
	{
		SPWeb parentWeb = ParentWeb;
		SPBasePermissions sPBasePermissions = (SPBasePermissions)parentWeb.Request.GetWebListPermMask(parentWeb.Url, InternalName);
		if (includeExternalDataSourcePerms && HasExternalDataSource)
		{
			try
			{
				SPListDataSource dataSource = DataSource;
				if (!dataSource.HasCreator)
				{
					sPBasePermissions = (SPBasePermissions)((ulong)sPBasePermissions & 0xFFFFFFFFFFFFFFFDuL);
				}
				if (!dataSource.HasUpdater)
				{
					sPBasePermissions = (SPBasePermissions)((ulong)sPBasePermissions & 0xFFFFFFFFFFFFFFFBuL);
				}
				if (!dataSource.SupportsDelete)
				{
					sPBasePermissions = (SPBasePermissions)((ulong)sPBasePermissions & 0xFFFFFFFFFFFFFFF7uL);
				}
			}
			catch (SPException ex)
			{
				Exception ex2;
				for (ex2 = ex; ex2 != null; ex2 = ex2.InnerException)
				{
					if (ex2 is MetadataObjectNotFoundException)
					{
						ULS.SendTraceTag(2213650u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Entity has been deleted, ListItems permissions removed as they can not be evaluated.");
						sPBasePermissions = (SPBasePermissions)((ulong)sPBasePermissions & 0xFFFFFFFFFFFFFFFDuL);
						sPBasePermissions = (SPBasePermissions)((ulong)sPBasePermissions & 0xFFFFFFFFFFFFFFFBuL);
						sPBasePermissions = (SPBasePermissions)((ulong)sPBasePermissions & 0xFFFFFFFFFFFFFFF7uL);
						break;
					}
				}
				if (ex2 == null)
				{
					throw;
				}
			}
		}
		return sPBasePermissions;
	}

	private void EnsureCurrentFolderInfo()
	{
		if (m_bFetchedInfoForCurrentFolder)
		{
			return;
		}
		SPWeb parentWeb = ParentWeb;
		string text = null;
		SPContext current = SPContext.Current;
		if (current != null)
		{
			text = current.QueryStringRootFolderUrl;
		}
		if (string.IsNullOrEmpty(text))
		{
			m_EffectivePermMaskForCurrentFolder = EffectiveBasePermissions;
		}
		else
		{
			bool pbPreFetched;
			SPBasePermissions listCurrentFolderInfo = (SPBasePermissions)parentWeb.Request.GetListCurrentFolderInfo(parentWeb.Url, InternalName, out m_CurrentFolderId, out pbPreFetched);
			if (pbPreFetched)
			{
				m_EffectivePermMaskForCurrentFolder = listCurrentFolderInfo;
			}
			else
			{
				SPListItem sPListItem = null;
				try
				{
					sPListItem = parentWeb.GetItem(text, false, false, false);
				}
				catch (UriFormatException)
				{
					sPListItem = null;
				}
				if (sPListItem == null)
				{
					m_EffectivePermMaskForCurrentFolder = EffectiveBasePermissions;
					if (current != null)
					{
						current.QueryStringRootFolderUrl = null;
					}
				}
				else
				{
					m_EffectivePermMaskForCurrentFolder = sPListItem.EffectiveBasePermissions;
					m_CurrentFolderId = sPListItem.ID;
				}
			}
		}
		m_bFetchedInfoForCurrentFolder = true;
	}

	/// <summary>Checks the permissions for the list and throws UnauthorizedAccessException if the current user does not have the specified set of rights.</summary>
	/// <param name="permissionMask">An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that specifies permissions for the list. See also <see cref="Overload:Microsoft.SharePoint.SPListItem.DoesUserHavePermissions" />. If the permission of the current user on the current list object does not include all the bits that are specified in the <paramref name="permissionMask" /> parameter, UnauthorizedAccessException is thrown. When the code is running within a Web application, the user may be redirected to /_layouts/AccessDenied.aspx.</param>
	public override void CheckPermissions(SPBasePermissions permissionMask)
	{
		SPSecurity.SetListInHttpContext(HttpContext.Current, InternalName);
		base.CheckPermissions(permissionMask);
	}

	public bool DoesUserHavePermissionsForUI(SPBasePermissions permissionMask)
	{
		if (permissionMask != SPBasePermissions.EmptyMask)
		{
			return (EffectiveBasePermissionsForUI & permissionMask) == permissionMask;
		}
		return true;
	}

	/// <summary>Checks the permissions of the list, and, optionally. checks the folder permissions.</summary>
	/// <returns>true if permissions succeeded; otherwise, false.</returns>
	/// <param name="permissionMask">An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that specifies permissions for the list.</param>
	/// <param name="checkFolder">true to check permissions against the current folder within the list; otherwise, false.</param>
	public bool DoesUserHavePermissions(SPBasePermissions permissionMask, bool checkFolder)
	{
		if (checkFolder)
		{
			return (EffectiveFolderPermissions & permissionMask) == permissionMask;
		}
		return (EffectiveBasePermissions & permissionMask) == permissionMask;
	}

	public bool DoesUserHavePermissionsForUI(SPBasePermissions permissionMask, bool checkFolder)
	{
		if (checkFolder)
		{
			return (EffectiveFolderPermissionsForUI & permissionMask) == permissionMask;
		}
		return (EffectiveBasePermissionsForUI & permissionMask) == permissionMask;
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPBasePermissions" />.</returns>
	/// <param name="userName"></param>
	public override SPBasePermissions GetUserEffectivePermissions(string userName)
	{
		return Microsoft.SharePoint.Utilities.SPUtility.GetPermissions(userName, ParentWeb, this, useCache: false);
	}

	[ClientCallableMethod(Name = "GetUserEffectivePermissions", OperationType = OperationType.Read)]
	internal SPBasePermissions_Client GetUserEffectivePermissions_Client([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string userName)
	{
		if (string.IsNullOrEmpty(userName))
		{
			throw new ArgumentNullException("userName");
		}
		return new SPBasePermissions_Client(GetUserEffectivePermissions(userName));
	}

	internal override SPBasePermissions GetUserEffectivePermissionsOptimized(SPUser user)
	{
		return Microsoft.SharePoint.Utilities.SPUtility.GetPermissionsOptimized(user, ParentWeb, this);
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPPermissionInfo" />.</returns>
	/// <param name="userName"></param>
	public override SPPermissionInfo GetUserEffectivePermissionInfo(string userName)
	{
		return Microsoft.SharePoint.Utilities.SPUtility.GetPermissionInfo(userName, ParentWeb, this);
	}

	/// <summary>Checks the permissions of a specified user on the list.</summary>
	/// <returns>true if permissions succeeded; otherwise, false.</returns>
	/// <param name="user">An <see cref="T:Microsoft.SharePoint.SPUser" /> object that specifies a user.</param>
	/// <param name="permissionMask">An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that specifies permissions for the list.</param>
	public bool DoesUserHavePermissions(SPUser user, SPBasePermissions permissionMask)
	{
		return Microsoft.SharePoint.Utilities.SPUtility.DoesUserHavePermissions(user, permissionMask, this);
	}

	/// <summary>Removes the local role assignments and reverts to role assignments from the parent list.</summary>
	[ClientCallable]
	public override void ResetRoleInheritance()
	{
		base.ResetRoleInheritance();
		m_arrListProps[33u, m_iRow] = SecurableObjectImpl.ScopeId;
	}

	/// <param name="CopyRoleAssignments"></param>
	/// <param name="ClearSubScopes"></param>
	[ClientCallable]
	public override void BreakRoleInheritance(bool copyRoleAssignments, bool clearSubscopes)
	{
		base.BreakRoleInheritance(copyRoleAssignments, clearSubscopes);
		m_arrListProps[33u, m_iRow] = SecurableObjectImpl.ScopeId;
	}

	private void SplitSendToLocationProperties()
	{
		string text = (string)m_arrListProps[32u, m_iRow];
		if (text == null)
		{
			m_SendToLocationName = "";
			m_SendToLocationUrl = "";
			return;
		}
		string[] array = text.Split('|');
		if (array.Length != 2)
		{
			m_SendToLocationName = "";
			m_SendToLocationUrl = "";
		}
		else
		{
			m_SendToLocationName = array[0];
			m_SendToLocationUrl = array[1];
		}
	}

	internal string CalculateCompositeSendToLocation()
	{
		string text = "";
		string text2 = "";
		if (!string.IsNullOrEmpty(SendToLocationName))
		{
			text = SendToLocationName.Replace("|", "");
		}
		if (!string.IsNullOrEmpty(SendToLocationUrl))
		{
			text2 = SendToLocationUrl.Replace("|", "");
		}
		return text + "|" + text2;
	}

	private SPFieldLookup GetResourcesField()
	{
		SPFieldLookup sPFieldLookup = Fields.GetFieldByInternalName("Facilities", bThrowException: false) as SPFieldLookup;
		if (sPFieldLookup == null)
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(912816185u, ULSCat.msoulscat_WSS_General, "CantFindFacilitiesField", BaseTemplate);
		}
		return sPFieldLookup;
	}

	internal void FixFieldsFromColumnTemplate()
	{
		SPWeb parentWeb = ParentWeb;
		SPSite site = parentWeb.Site;
		SqlSession sqlSession = site.SqlSession;
		HybridDictionary hybridDictionary = new HybridDictionary();
		using (new SPSecurityOnOperationScope(SPSecurity.SPOperationCode.ReadOnlyOpenPermissionCheck, this))
		{
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_ListUnghostedFieldTemplatesInList(site.ID, parentWeb.ID, ID);
			((SqlCommand)sPSqlCommand).CommandTimeout = 0;
			using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sPSqlCommand);
			while (sqlDataReader.Read())
			{
				Guid guid = (Guid)sqlDataReader[0];
				hybridDictionary[guid] = sqlDataReader[1] as string;
			}
		}
		Dictionary<Guid, bool> dictionary = SPBaseFieldId.FieldIdsOfBaseType(BaseType);
		if (dictionary != null)
		{
			string text = site.ServerRelativeUrl;
			if (Microsoft.SharePoint.Utilities.SPUtility.StsStartsWith(text, "/"))
			{
				text = text.Substring(1);
			}
			using (new SPSecurityOnOperationScope(SPSecurity.SPOperationCode.ReadOnlyOpenPermissionCheck, this))
			{
				SPStoredProceduresContent.tvpArrayOfGuids FieldIdData;
				using SPSqlCommand sPSqlCommand2 = SPStoredProceduresContent.proc_GetUnghostedBaseFieldTemplateInSite(site.ID, text, out FieldIdData);
				foreach (Guid key in dictionary.Keys)
				{
					FieldIdData.Add(key);
				}
				using SqlDataReader sqlDataReader2 = sqlSession.ExecuteReader(sPSqlCommand2);
				while (true)
				{
					if (sqlDataReader2.Read())
					{
						if (!sqlDataReader2.IsDBNull(1))
						{
							Guid guid2 = (Guid)sqlDataReader2[0];
							hybridDictionary[guid2] = sqlDataReader2[1] as string;
						}
					}
					else if (!sqlDataReader2.NextResult())
					{
						break;
					}
				}
			}
		}
		HybridDictionary hybridDictionary2 = new HybridDictionary();
		foreach (Guid key2 in hybridDictionary.Keys)
		{
			SPField sPField = Fields[key2];
			string text2 = hybridDictionary[key2] as string;
			if (sPField != null)
			{
				if (sPField.Type == SPFieldType.Calculated || sPField.Type == SPFieldType.Computed)
				{
					hybridDictionary2[key2] = text2;
				}
				else
				{
					fixFieldShema(sPField, text2);
				}
			}
		}
		foreach (Guid key3 in hybridDictionary2.Keys)
		{
			SPField fld = Fields[key3];
			string strXml = hybridDictionary[key3] as string;
			fixFieldShema(fld, strXml);
		}
	}

	private void fixFieldShema(SPField fld, string strXml)
	{
		bool flag = false;
		Guid id = fld.Id;
		SPWeb parentWeb = ParentWeb;
		if (!string.IsNullOrEmpty(strXml) && fld.FromBaseType)
		{
			string fieldAttributeValue = fld.GetFieldAttributeValue("Type");
			string text = null;
			string schemaXml = fld.SchemaXml;
			int num = strXml.IndexOf(">", StringComparison.OrdinalIgnoreCase);
			int startIndex = schemaXml.IndexOf(">", StringComparison.OrdinalIgnoreCase);
			if (num >= 0)
			{
				string text2 = strXml.Substring(0, num);
				int num2 = text2.IndexOf(" Type=", StringComparison.OrdinalIgnoreCase);
				if (num2 > 0)
				{
					num2++;
					text2 = text2.Substring(num2);
					num2 = text2.IndexOf("\"", StringComparison.OrdinalIgnoreCase);
					if (num2 > 0)
					{
						int num3 = text2.IndexOf("\"", num2 + 1, StringComparison.OrdinalIgnoreCase);
						if (num3 > num2)
						{
							text = text2.Substring(num2 + 1, num3 - num2 - 1);
						}
					}
				}
				flag = fieldAttributeValue != text;
				if (fld.Type == SPFieldType.Computed)
				{
					strXml = strXml.Substring(0, num) + schemaXml.Substring(startIndex);
				}
			}
		}
		if (fld.Type == SPFieldType.Lookup && !flag && fld is SPFieldLookup sPFieldLookup)
		{
			strXml = EnsureLookupFieldSchemaXmlHasList(sPFieldLookup.LookupList, strXml);
		}
		if (fld.FromBaseType && flag)
		{
			return;
		}
		if (SPLocalizationCollection.HasLocalizations(strXml))
		{
			using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
			{
				try
				{
					ParentWeb.FieldLocalizations?.Localize(strXml, out strXml);
				}
				catch (UnauthorizedAccessException)
				{
				}
			}
		}
		try
		{
			if (fld is SPFieldDateTime && parentWeb.RegionalSettings.CalendarType != 1)
			{
				SPField sPField = parentWeb.AvailableFields[id] as SPFieldDateTime;
				if (sPField != null && !string.IsNullOrEmpty(sPField.DefaultValue) && sPField.DefaultValue.EndsWith("Z", StringComparison.OrdinalIgnoreCase))
				{
					XmlDocument xmlDocument = new XmlDocument();
					using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(strXml)))
					{
						xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
						xmlDocument.Load(xmlTextReader);
					}
					if (xmlDocument.DocumentElement.SelectSingleNode("Default") is XmlElement xmlElement)
					{
						if (!SPGlobal.GetNamedIntItem(xmlDocument.DocumentElement, "CalType", out var iValue) || iValue == 0)
						{
							iValue = parentWeb.RegionalSettings.CalendarType;
						}
						string innerText = xmlElement.InnerText;
						xmlElement.InnerText = Microsoft.SharePoint.Utilities.SPUtility.GregorianISOToIntlISODate(parentWeb, innerText, iValue);
						fld.SchemaXml = xmlDocument.DocumentElement.OuterXml;
					}
					else
					{
						fld.SchemaXml = strXml;
					}
				}
				else
				{
					fld.SchemaXml = strXml;
				}
			}
			else
			{
				fld.SchemaXml = strXml;
			}
		}
		catch (SPException ex2)
		{
			ULS.SendTraceTag(2142736u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Error Update Field with id '{0}' for list {1} with schema {2},  Exception: {3}", id.ToString("B"), InternalName, strXml, ex2);
		}
	}

	private string EnsureLookupFieldSchemaXmlHasList(string strLookupList, string strXml)
	{
		if (string.IsNullOrEmpty(strLookupList))
		{
			return strXml;
		}
		if (string.IsNullOrEmpty(strXml))
		{
			return strXml;
		}
		XmlDocument xmlDocument = new XmlDocument();
		try
		{
			using XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(strXml));
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		catch (Exception)
		{
			using XmlTextReader xmlTextReader2 = new XmlTextReader(new StringReader(SPStringUtility.RemoveControlChars(strXml)));
			xmlTextReader2.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader2);
		}
		XmlNode documentElement = xmlDocument.DocumentElement;
		string namedStringItem = SPGlobal.GetNamedStringItem(documentElement, "Type");
		if (string.IsNullOrEmpty(namedStringItem) || SPField.GetFieldType(namedStringItem) != SPFieldType.Lookup)
		{
			return strXml;
		}
		if (string.IsNullOrEmpty(SPGlobal.GetNamedStringItem(documentElement, "List")))
		{
			SPGlobal.SetNamedStringItem(documentElement.OwnerDocument, documentElement, "List", strLookupList);
			return documentElement.OuterXml;
		}
		return strXml;
	}

	/// <summary>Verifies that the list supports the specified content type.</summary>
	/// <returns>true if the list supports the content type; otherwise, false.</returns>
	/// <param name="id">An <see cref="T:Microsoft.SharePoint.SPContentTypeId" /> object that represents the content type identifier. </param>
	public bool IsContentTypeAllowed(SPContentTypeId id)
	{
		if (BaseType == SPBaseType.DocumentLibrary)
		{
			if (id.IsFile || id.IsNonDiscussionFolder)
			{
				if (id.IsChildOf(SPBuiltInContentTypeId.WikiDocument) && BaseTemplate != SPListTemplateType.WebPageLibrary)
				{
					return false;
				}
				return true;
			}
			return false;
		}
		if (id.IsFile)
		{
			return false;
		}
		return true;
	}

	/// <summary>Verifies that the list supports the specified content type.</summary>
	/// <returns>true if the list supports the content type; otherwise, false.</returns>
	/// <param name="ct">An <see cref="T:Microsoft.SharePoint.SPContentType" /> object that represents the content type.  </param>
	public bool IsContentTypeAllowed(SPContentType ct)
	{
		if (ct == null)
		{
			throw new ArgumentNullException("ct");
		}
		return IsContentTypeAllowed(ct.Id);
	}

	internal void ProvisionField(SPField fld, SPAddFieldOptions op, bool bRecurAllowed, bool bAddToDefaultView, Dictionary<Guid, bool> dictAdd)
	{
		SPField fieldById = Fields.GetFieldById(fld.Id, bThrowException: false);
		if (fieldById != null)
		{
			return;
		}
		dictAdd[fld.Id] = true;
		if (bRecurAllowed)
		{
			IList<Guid> fieldRefIds = fld.FieldRefIds;
			if (fieldRefIds != null)
			{
				foreach (Guid item in fieldRefIds)
				{
					if (!dictAdd.ContainsKey(item))
					{
						SPField sPField = ParentWeb.AvailableFields[item];
						ProvisionField(sPField, op, sPField.FieldRefIds != null && sPField.FieldRefIds.Count > 0, bAddToDefaultView: false, dictAdd);
					}
				}
			}
		}
		SPFieldMultiLineText sPFieldMultiLineText = fld as SPFieldMultiLineText;
		if (fld is SPFieldCalculated sPFieldCalculated)
		{
			sPFieldCalculated.Formula = sPFieldCalculated.DisplayFormulaFromListFields(Fields);
		}
		if (sPFieldMultiLineText != null && sPFieldMultiLineText.RichText && BaseType == SPBaseType.DocumentLibrary)
		{
			sPFieldMultiLineText.RichText = false;
			Fields.AddFieldAsXml(sPFieldMultiLineText.SchemaXmlWithResourceTokens, bAddToDefaultView, op);
		}
		else
		{
			Fields.AddFieldAsXml(fld.SchemaXmlWithResourceTokens, bAddToDefaultView, op);
		}
		if (!fld.TitleResource.ResxBased)
		{
			SPField sPField2 = Fields[fld.Id];
			sPField2.TitleResource.CopyValues(fld.TitleResource);
			sPField2.TitleResource.UpdateInternal();
		}
		if (!fld.DescriptionResource.ResxBased)
		{
			SPField sPField3 = Fields[fld.Id];
			sPField3.DescriptionResource.CopyValues(fld.DescriptionResource);
			sPField3.DescriptionResource.UpdateInternal();
		}
	}

	internal string GetKnowledge(string syncScope)
	{
		string text = "vti_Knowledge";
		if (!string.IsNullOrEmpty(syncScope))
		{
			text = text + "_" + syncScope;
		}
		return (string)Properties[text];
	}

	internal static string GenerateKnowledgePropertyName(string syncScope)
	{
		string text = "vti_Knowledge";
		if (!string.IsNullOrEmpty(syncScope))
		{
			text = text + "_" + syncScope;
		}
		return text;
	}

	internal void DirtySPFormCollection()
	{
		if (m_Forms != null)
		{
			ULS.SendTraceTag(842490987u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Dirty the SPFormCollection and list cache for list {0}", ID.ToString("B"));
			m_Forms.SetDirty();
			DirtyProps();
		}
		if (m_LightweightForms != null)
		{
			ULS.SendTraceTag(842490988u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Dirty the light weight SPFormCollection and list cache for list {0}", ID.ToString("B"));
			m_LightweightForms.SetDirty();
			DirtyProps();
		}
	}

	private void SetServerRelativeDefaultFormUrl(PAGETYPE pageType, string serverRelativeUrl)
	{
		bool flag = false;
		bool flag2 = false;
		SPForm sPForm = null;
		SPFile sPFile = null;
		SPLimitedWebPartManager sPLimitedWebPartManager = null;
		if (PAGETYPE.PAGE_EDITFORM != pageType && PAGETYPE.PAGE_DISPLAYFORM != pageType && PAGETYPE.PAGE_NEWFORM != pageType)
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(859060067u, ULSCat.msoulscat_WSS_General, "InvalidPageTypeForAForm", pageType.ToString(), PAGETYPE.PAGE_EDITFORM.ToString(), PAGETYPE.PAGE_DISPLAYFORM.ToString(), PAGETYPE.PAGE_NEWFORM.ToString());
		}
		if (string.IsNullOrEmpty(serverRelativeUrl))
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(859060068u, ULSCat.msoulscat_WSS_General, "serverRelativeUrl", typeof(ArgumentNullException));
		}
		if (IsUserInformationList)
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(1647600234u, ULSCat.msoulscat_WSS_General, "CantCustomizeFormsForUserInformationList");
		}
		try
		{
			sPForm = Forms[serverRelativeUrl];
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(842490989u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "An ArgumentException was thrown trying to get an SPForm for Url {0}.  This may indicate that the SPFormCollection is out of date.  Will refresh the collection and try again.  Details: {1}", serverRelativeUrl, ex.ToString());
			DirtySPFormCollection();
			sPForm = Forms[serverRelativeUrl];
		}
		if (pageType != sPForm.Type)
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(859060069u, ULSCat.msoulscat_WSS_General, "SPFormUrlDoesNotMatchPageType", serverRelativeUrl, pageType.ToString(), sPForm.Type.ToString(), pageType.ToString());
		}
		sPFile = ParentWeb.GetFile(sPForm.ServerRelativeUrl);
		sPLimitedWebPartManager = sPFile.GetLimitedWebPartManager(PersonalizationScope.Shared);
		foreach (System.Web.UI.WebControls.WebParts.WebPart webPart3 in sPLimitedWebPartManager.WebParts)
		{
			if (webPart3 is IListWebPart listWebPart && pageType == listWebPart.PageType)
			{
				flag = true;
				ULS.SendTraceTag(842490990u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "The web part {0} of page type {1} implements IListWebPart.  SPViewFlags for the web part are {2}.", webPart3.GetType().ToString(), pageType.ToString(), listWebPart.ViewFlags.ToString());
				if (SPViewFlags.Default != (listWebPart.ViewFlags & SPViewFlags.Default))
				{
					listWebPart.ViewFlags |= SPViewFlags.Default;
					ULS.SendTraceTag(842490991u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "The {0} SPViewFlag was added and current SPViewFlags were changed to {1}.", SPViewFlags.Default.ToString(), listWebPart.ViewFlags.ToString());
					sPLimitedWebPartManager.SaveChanges(webPart3);
					flag2 = true;
				}
			}
		}
		if (!flag)
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(859060070u, ULSCat.msoulscat_WSS_General, "SPFormNotFoundThatImplementsIListWebPart", serverRelativeUrl);
		}
		ULS.SendTraceTag(842490992u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "New default form is {0}, page type {1}", sPForm.Url, sPForm.Type.ToString());
		foreach (SPForm form in Forms)
		{
			bool flag3 = Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(sPForm.Url, form.Url);
			ULS.SendTraceTag(842490993u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Inspecting form {0}, page type {1} to change it to a non-default form.", form.Url, form.Type.ToString());
			if (flag3 || sPForm.Type != form.Type)
			{
				continue;
			}
			sPFile = ParentWeb.GetFile(form.ServerRelativeUrl);
			sPLimitedWebPartManager = sPFile.GetLimitedWebPartManager(PersonalizationScope.Shared);
			foreach (System.Web.UI.WebControls.WebParts.WebPart webPart4 in sPLimitedWebPartManager.WebParts)
			{
				if (!(webPart4 is IListWebPart listWebPart2) || pageType != listWebPart2.PageType)
				{
					continue;
				}
				ULS.SendTraceTag(842490994u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "The web part {0} of page type {1} implements IListWebPart.  SPViewFlags for the web part are {2}.", webPart4.GetType().ToString(), pageType.ToString(), listWebPart2.ViewFlags.ToString());
				if (SPViewFlags.Default == (listWebPart2.ViewFlags & SPViewFlags.Default))
				{
					listWebPart2.ViewFlags &= ~SPViewFlags.Default;
					if (SPViewFlags.None == listWebPart2.ViewFlags)
					{
						listWebPart2.ViewFlags = SPViewFlags.Html;
					}
					ULS.SendTraceTag(842490995u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "The {0} SPViewFlag was removed and current SPViewFlags were changed to {1}.", SPViewFlags.Default.ToString(), listWebPart2.ViewFlags.ToString());
					sPLimitedWebPartManager.SaveChanges(webPart4);
					flag2 = true;
				}
			}
		}
		if (flag2)
		{
			DirtySPFormCollection();
		}
	}

	private string GetServerRelativeDefaultFormUrl(PAGETYPE pageType, bool useMobileForm)
	{
		SPForm sPForm = null;
		string text = null;
		if (PAGETYPE.PAGE_EDITFORM != pageType && PAGETYPE.PAGE_DISPLAYFORM != pageType && PAGETYPE.PAGE_NEWFORM != pageType)
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(859060071u, ULSCat.msoulscat_WSS_General, "InvalidPageTypeForAForm", pageType.ToString(), PAGETYPE.PAGE_EDITFORM.ToString(), PAGETYPE.PAGE_DISPLAYFORM.ToString(), PAGETYPE.PAGE_NEWFORM.ToString());
		}
		sPForm = Forms[pageType];
		if (sPForm == null)
		{
			ULS.SendTraceTag(842490996u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Failed to find the default form for PAGETYPE {0}.  Details: {1}", pageType.ToString(), Microsoft.SharePoint.Utilities.SPUtility.StackTraceString(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable));
			return null;
		}
		if (useMobileForm)
		{
			text = sPForm.MobileUrl;
			if (!string.IsNullOrEmpty(text))
			{
				text = ParentWeb.GetServerRelativeUrlFromUrl(text);
			}
		}
		else
		{
			text = sPForm.ServerRelativeUrl;
		}
		return text;
	}

	/// <returns>Returns <see cref="T:System.Collections.ObjectModel.Collection`1" />.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.CollectionOfSPTypesReturnType)]
	public Collection<SPListItemInfo> GetItemsWithUniquePermissions()
	{
		return GetItemsWithUniquePermissions(int.MaxValue, folderOnly: false);
	}

	/// <returns>Returns <see cref="T:System.Collections.ObjectModel.Collection`1" />.</returns>
	/// <param name="maxItemToReturn"></param>
	/// <param name="folderOnly"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.CollectionOfSPTypesReturnType)]
	public Collection<SPListItemInfo> GetItemsWithUniquePermissions(int maxItemToReturn, bool folderOnly)
	{
		ParentWeb.CheckCurrentUserIsSiteAdmin();
		return GetItemsWithUniquePermissionsInternal(maxItemToReturn, folderOnly);
	}

	internal Collection<SPListItemInfo> GetItemsWithUniquePermissionsInternal(int maxItemToReturn, bool folderOnly)
	{
		Collection<SPListItemInfo> collection = new Collection<SPListItemInfo>();
		if (!HasUniqueScopes)
		{
			return collection;
		}
		bool flag = SPBaseType.DocumentLibrary == BaseType;
		bool flag2 = SPBaseType.Issue == BaseType;
		bool flag3 = SPListTemplateType.Links == BaseTemplate;
		int value = ((!flag) ? ((flag2 || flag3) ? 1 : 2) : 0);
		using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_SecGetItemsWithUniquePermissions(ParentWeb.Site.ID, ParentWeb.ID, ID, value, maxItemToReturn, folderOnly))
		{
			using SqlDataReader sqlDataReader = ParentWeb.Site.SqlSession.ExecuteReader(sPSqlCommand);
			if (sqlDataReader.HasRows)
			{
				while (sqlDataReader.Read())
				{
					string url = sqlDataReader.GetString(0);
					int @int = sqlDataReader.GetInt32(1);
					string title = (sqlDataReader.IsDBNull(2) ? null : sqlDataReader.GetString(2));
					bool boolean = sqlDataReader.GetBoolean(3);
					SPListItemInfo item = new SPListItemInfo(url, @int, title, boolean);
					collection.Add(item);
				}
			}
		}
		return collection;
	}

	private void UpdateEventListDefaultContentType()
	{
		if (BaseTemplate != SPListTemplateType.Events || !ContentTypesEnabled)
		{
			return;
		}
		SPContentTypeId[] array = new SPContentTypeId[4]
		{
			SPBuiltInContentTypeId.ScheduleAndResourceReservation,
			SPBuiltInContentTypeId.ResourceReservation,
			SPBuiltInContentTypeId.Schedule,
			SPBuiltInContentTypeId.Event
		};
		Dictionary<SPContentTypeId, SPContentType> dictionary = new Dictionary<SPContentTypeId, SPContentType>();
		SPContentTypeId[] array2 = array;
		for (int i = 0; i < array2.Length; i++)
		{
			SPContentTypeId sPContentTypeId = array2[i];
			foreach (SPContentType contentType in ContentTypes)
			{
				SPContentTypeId id = contentType.Id;
				if (id.IsChildOf(sPContentTypeId) && id.Generations == sPContentTypeId.Generations + 1)
				{
					dictionary[sPContentTypeId] = contentType;
					break;
				}
			}
		}
		HashSet<SPContentTypeId> hashSet = new HashSet<SPContentTypeId>();
		if (!EnablePeopleSelector && !EnableResourceSelector)
		{
			hashSet.Add(SPBuiltInContentTypeId.Event);
		}
		else if (EnablePeopleSelector && !EnableResourceSelector)
		{
			hashSet.Add(SPBuiltInContentTypeId.Schedule);
		}
		else if (!EnablePeopleSelector && EnableResourceSelector)
		{
			hashSet.Add(SPBuiltInContentTypeId.ResourceReservation);
		}
		else
		{
			hashSet.Add(SPBuiltInContentTypeId.ResourceReservation);
			hashSet.Add(SPBuiltInContentTypeId.ScheduleAndResourceReservation);
		}
		List<SPContentType> list = new List<SPContentType>();
		SPContentTypeId[] array3 = array;
		foreach (SPContentTypeId sPContentTypeId2 in array3)
		{
			if (!hashSet.Contains(sPContentTypeId2))
			{
				continue;
			}
			if (!dictionary.ContainsKey(sPContentTypeId2))
			{
				SPContentType sPContentType2 = ParentWeb.AvailableContentTypes[sPContentTypeId2];
				if (sPContentType2 == null)
				{
					continue;
				}
				dictionary[sPContentTypeId2] = ContentTypes.Add(sPContentType2);
			}
			list.Add(dictionary[sPContentTypeId2]);
		}
		RootFolder.UniqueContentTypeOrder = list;
	}

	[ClientCallable]
	public string SaveAsNewView(string oldName, string newName, bool privateView, Uri uri)
	{
		SPView sPView = null;
		SPView sPView2 = null;
		NameValueCollection nameValueCollection = new NameValueCollection();
		Dictionary<string, FilterOperation> dictionary = new Dictionary<string, FilterOperation>();
		Guid guid = Guid.Parse(oldName);
		string text = string.Empty;
		string sortDir = string.Empty;
		string empty = string.Empty;
		sPView2 = Views[guid];
		sPView = Views.GetViewByDisplayName(newName);
		if (sPView == null)
		{
			SPViewCollection.SPViewType type = SPViewCollection.StringToSPViewType(sPView2.Type);
			sPView = Views.Add(newName, sPView2.ViewFields.ToStringCollection(), sPView2.Query, sPView2.RowLimit, sPView2.Paged, bMakeViewDefault: false, type, privateView);
		}
		empty = sPView2.ListViewXml;
		string url = uri.ToString();
		nameValueCollection = parseUrlInplaceview(url);
		if (nameValueCollection != null)
		{
			dictionary = GetFilterOperationsFromUrl(nameValueCollection);
		}
		if (nameValueCollection != null && dictionary != null)
		{
			XmlElement xmlElement = SPDataSourceView.ModifyQueryForMultipleFilters(this, empty, dictionary);
			empty = ((xmlElement == null) ? DataFormWebPart.ApplyFilterToSelectCommandHelper(empty, dictionary, bCalledForceDataBind: false, newName, this) : xmlElement.OuterXml);
			string[] values = nameValueCollection.GetValues("SortField");
			if (values != null)
			{
				text = values[0];
			}
			values = nameValueCollection.GetValues("SortDir");
			if (values != null)
			{
				sortDir = ((!(values[0] == "Desc")) ? "ascending" : "descending");
			}
			if (text.Length > 0)
			{
				XmlElement xmlElement2 = DataFormWebPart.SetAdHocSortClauseForSPDataSource(text, sortDir, empty);
				empty = xmlElement2.OuterXml;
			}
		}
		sPView.SetViewXml(empty);
		sPView.Update();
		url = sPView.ServerRelativeUrl;
		if (privateView)
		{
			url = url.Substring(0, url.LastIndexOf('/'));
			url += "/PersonalViews.aspx?PageView=Personal&ShowWebPart=";
			url += sPView.InternalName;
		}
		return url;
	}

	private NameValueCollection parseUrlInplaceview(string url)
	{
		NameValueCollection nameValueCollection = new NameValueCollection();
		url = url.Replace('-', '&');
		url = HttpUtility.UrlDecode(url);
		int num = url.IndexOf('=');
		if (num == -1)
		{
			return null;
		}
		num++;
		url = url.Substring(num);
		string[] array = url.Split('&');
		string[] array2 = array;
		foreach (string str in array2)
		{
			string text = HttpUtility.UrlDecode(str);
			num = text.IndexOf('=');
			if (num == -1)
			{
				return null;
			}
			string text2 = text.Substring(0, num);
			string text3 = text.Substring(num + 1);
			if (string.IsNullOrEmpty(text2) || string.IsNullOrEmpty(text3))
			{
				continue;
			}
			if (text2.StartsWith("FilterField", StringComparison.Ordinal))
			{
				try
				{
					SPField field = Fields.GetField(text3);
					string displayNameSrcField = field.DisplayNameSrcField;
					if (displayNameSrcField != null)
					{
						nameValueCollection.Add(text2, displayNameSrcField);
					}
					else
					{
						nameValueCollection.Add(text2, text3);
					}
				}
				catch
				{
					return null;
				}
			}
			else
			{
				nameValueCollection.Add(text2, text3);
			}
		}
		return nameValueCollection;
	}

	internal Dictionary<string, FilterOperation> GetFilterOperationsFromUrl(NameValueCollection coll)
	{
		Dictionary<int, string> dictionary = new Dictionary<int, string>();
		Dictionary<string, FilterOperation> dictionary2 = new Dictionary<string, FilterOperation>();
		string[] allKeys = coll.AllKeys;
		foreach (string text in allKeys)
		{
			if (string.IsNullOrEmpty(text))
			{
				continue;
			}
			if (text.StartsWith("FilterFields", StringComparison.Ordinal))
			{
				int key = int.Parse(text.Substring(text.Length - 1), CultureInfo.InvariantCulture);
				string text2 = coll.GetValues(text)[0];
				if (text2 != null)
				{
					dictionary.Add(key, text2);
				}
			}
			else if (text.StartsWith("FilterField", StringComparison.Ordinal))
			{
				int key2 = int.Parse(text.Substring(text.Length - 1), CultureInfo.InvariantCulture);
				string text3 = coll.GetValues(text)[0];
				if (text3 != null)
				{
					dictionary.Add(key2, text3);
				}
			}
			else if (text.StartsWith("FilterValues", StringComparison.Ordinal))
			{
				int key3 = int.Parse(text.Substring(text.Length - 1), CultureInfo.InvariantCulture);
				if (!dictionary.ContainsKey(key3))
				{
					return null;
				}
				string key4 = dictionary[key3];
				if (!dictionary2.ContainsKey(key4))
				{
					FilterOperation filterOperation = new FilterOperation();
					filterOperation.FilterValue = coll.GetValues(text)[0];
					filterOperation.IsFromQueryString = true;
					filterOperation.OperationType = "In";
					filterOperation.IsMultipleFilter = true;
					dictionary2.Add(key4, filterOperation);
				}
			}
			else if (text.StartsWith("FilterValue", StringComparison.Ordinal))
			{
				int key5 = int.Parse(text.Substring(text.Length - 1), CultureInfo.InvariantCulture);
				if (!dictionary.ContainsKey(key5))
				{
					return null;
				}
				string key6 = dictionary[key5];
				FilterOperation filterOperation2 = new FilterOperation();
				filterOperation2.FilterValue = coll.GetValues(text)[0];
				filterOperation2.IsFromQueryString = true;
				dictionary2.Add(key6, filterOperation2);
			}
		}
		return dictionary2;
	}

	internal bool CanManageSharingLinkForNewDocument(bool isReadWrite, bool checkFolder)
	{
		return SPShareByLinkImplementation.CanManageSharingLinkForNewDocument(this, checkFolder, isReadWrite, SPShareByLinkHelper.SharingType.Default);
	}

	[ClientCallable]
	internal string CreateDocumentAndGetEditLink(string fileName, string folderPath, int documentTemplateType)
	{
		if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.TouchAppDocCreation))
		{
			ULS.SendTraceTag(5646024u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "The TouchAppDocCreation flight is not enabled.");
			throw new NotSupportedException();
		}
		if (documentTemplateType <= 0 || documentTemplateType >= 6)
		{
			throw new ArgumentException("Document template type is out of range.", "documentTemplateType");
		}
		SPFolder folder = ParentWeb.GetFolder(RootFolderUrl + "/" + folderPath);
		if (!folder.Exists)
		{
			throw new ArgumentException("The folder does not exist.", "folderPath");
		}
		if (folder.ParentList.ID != ID)
		{
			throw new ArgumentException("The folder does not exist in the current list.", "folderPath");
		}
		if (documentTemplateType == 4)
		{
			return CreateContainerDocument(fileName, folder, "OneNote.Notebook").GetWOPIFrameUrl(SPWOPIFrameAction.Edit);
		}
		return CreateDocument(fileName, folder, (SPDocumentTemplateType)documentTemplateType).GetWOPIFrameUrl(SPWOPIFrameAction.Edit);
	}

	internal SPListItem CreateContainerDocument(string fileName, SPFolder targetFolder, string progId)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("CreateContainerDocument", TaggingUtilities.ReserveTag(7120342u), TaggingUtilities.ReserveTag(7120343u), TaggingUtilities.ReserveTag(7120344u));
		if (string.IsNullOrEmpty(fileName))
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7120345u), "fileName is not set.");
			throw new ArgumentException("fileName is not set", "fileName");
		}
		try
		{
			if (targetFolder.SubFolders[fileName].Exists)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7120346u), SPResource.GetString("FileNameExists"));
				throw new SPException(SPResource.GetString("FileNameExists"));
			}
		}
		catch (ArgumentException)
		{
		}
		try
		{
			SPFolder sPFolder = targetFolder.SubFolders.Add(fileName);
			targetFolder.Update();
			SPListItem item = sPFolder.Item;
			item.ProgId = progId;
			item.Update();
			sPReliabilityMonitor.Success();
			return item;
		}
		catch (Exception ex2)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex2);
			throw;
		}
	}

	[ClientCallable]
	internal SPListItem CreateDocument(string fileName, SPFolder targetFolder, SPDocumentTemplateType templateType)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("CreateDocumentFromTemplateType", TaggingUtilities.ReserveTag(5252418u), TaggingUtilities.ReserveTag(5252420u), TaggingUtilities.ReserveTag(6104333u));
		try
		{
			if (templateType <= SPDocumentTemplateType.Invalid || templateType >= SPDocumentTemplateType.Max)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5252419u), "invalid templateType.");
				throw new SPException(SPResource.GetString("InvalidDoclibTemplateType", templateType));
			}
			SPListItem sPListItem = CreateDocumentCore(fileName, targetFolder, string.Empty, null, null, templateType);
			if (sPListItem != null)
			{
				sPReliabilityMonitor.Success();
			}
			else
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5252421u), "CreateDocument newItem is null.");
			}
			return sPListItem;
		}
		catch (Exception ex)
		{
			if (ex is SPException)
			{
				SPException ex2 = ex as SPException;
				switch (ex2.ErrorCode)
				{
				case -2147023080:
				case -2130575282:
				case -2130245277:
				case -2130239147:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6354594u), ex);
					break;
				case -2130575257:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6104334u), ex);
					break;
				case -2147024738:
				case -2130245361:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6165398u), ex);
					break;
				case -2147018894:
				case -2130245250:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6165399u), ex);
					break;
				}
			}
			sPReliabilityMonitor.UnexpectedFailure(ex);
			throw;
		}
	}

	[ClientCallableMethod(Name = "CreateDocumentFromTemplateStream")]
	internal SPListItem CreateDocument(string fileName, SPFolder targetFolder, string extension, Stream templateStream)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("CreateDocumentFromTemplateStream", TaggingUtilities.ReserveTag(6898949u), TaggingUtilities.ReserveTag(6898950u), TaggingUtilities.ReserveTag(6898951u));
		if (templateStream == null)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6898952u), "CreateDocumentFromTemplateBytes templateStream is null.");
			throw new ArgumentNullException("templateStream");
		}
		return CreateDocumentInternal(fileName, targetFolder, extension, null, templateStream, sPReliabilityMonitor);
	}

	[ClientCallableMethod(Name = "CreateDocumentFromTemplateBytes")]
	internal SPListItem CreateDocument(string fileName, SPFolder targetFolder, byte[] templateBytes, string extension)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("CreateDocumentFromTemplateBytes", TaggingUtilities.ReserveTag(5252422u), TaggingUtilities.ReserveTag(6104335u), TaggingUtilities.ReserveTag(6104336u));
		if (templateBytes == null || templateBytes.Length == 0)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5252423u), "CreateDocumentFromTemplateBytes templateBytes is empty or null.");
			throw new ArgumentNullException("templateBytes");
		}
		return CreateDocumentInternal(fileName, targetFolder, extension, templateBytes, null, sPReliabilityMonitor);
	}

	internal SPListItem CreateDocumentInternal(string fileName, SPFolder targetFolder, string extension, byte[] templateBytes, Stream templateStream, SPReliabilityMonitor monitor)
	{
		try
		{
			SPListItem sPListItem = null;
			sPListItem = ((templateBytes == null) ? CreateDocumentCore(fileName, targetFolder, extension, null, templateStream, SPDocumentTemplateType.Invalid) : CreateDocumentCore(fileName, targetFolder, extension, templateBytes, null, SPDocumentTemplateType.Invalid));
			if (sPListItem != null)
			{
				monitor.Success();
			}
			else
			{
				monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5252425u), "CreateDocumentFromTemplateBytes newItem is null.");
			}
			return sPListItem;
		}
		catch (Exception ex)
		{
			monitor.UnexpectedFailure(ex);
			throw;
		}
	}

	private SPListItem CreateDocumentCore(string fileName, SPFolder targetFolder, string extension, byte[] templateBytes, Stream templateStream, SPDocumentTemplateType templateType)
	{
		uint startTag = TaggingUtilities.ReserveTag(5252426u);
		uint successTag = TaggingUtilities.ReserveTag(5252431u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6165400u);
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("CreateDocumentCore", startTag, successTag, unexpectedFailureTag);
		try
		{
			if (targetFolder == null)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5252427u), "targetFolder Null");
				throw new ArgumentNullException("targetFolder");
			}
			if (targetFolder.ParentList.ID != ID)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5252428u), "targetFolder does not belong to the current list");
				throw new ArgumentException("targetFolder does not belong to the current list", "targetFolder");
			}
			if (templateType == SPDocumentTemplateType.Invalid && string.IsNullOrEmpty(fileName) && string.IsNullOrEmpty(extension))
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5252429u), "fileName and file extension both undefined while templateType is not used");
				throw new ArgumentNullException("fileName");
			}
			ULS.SendTraceTag(3991680u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "CreateDocument Start: creating new document " + (string.IsNullOrEmpty(fileName) ? "<default file>" : fileName) + ", folder: " + targetFolder.Name + ((templateType != SPDocumentTemplateType.Invalid) ? (", templateType:" + templateType) : (", templateBytes length: " + ((templateBytes != null) ? templateBytes.Length : templateStream.Length))));
			if (templateType != SPDocumentTemplateType.Invalid)
			{
				string text = string.Empty;
				if (TemplateTypeInfo.ContainsKey(templateType))
				{
					text = ((DocumentTemplateInformation)TemplateTypeInfo[templateType]).filePath;
				}
				string versionedGenericSetupPath = Microsoft.SharePoint.Utilities.SPUtility.GetVersionedGenericSetupPath("template\\" + ParentWeb.Language.ToString(CultureInfo.InvariantCulture) + "\\sts\\doctemp\\", ParentWeb.Site.CompatibilityLevel);
				if (!string.IsNullOrEmpty(text))
				{
					text = versionedGenericSetupPath + text;
				}
				if (string.IsNullOrEmpty(fileName))
				{
					fileName = GetNewFileNameForTemplate(targetFolder, Path.GetExtension(text));
				}
				if (s_templateFileDcit.ContainsKey(text))
				{
					templateBytes = s_templateFileDcit[text];
				}
				else
				{
					using (SecurityContext.RevertToSelf())
					{
						using (FileStream fileStream = System.IO.File.OpenRead(text))
						{
							templateBytes = new byte[fileStream.Length];
							fileStream.Read(templateBytes, 0, (int)fileStream.Length);
							fileStream.Close();
						}
						s_templateFileDcit[text] = templateBytes;
					}
				}
			}
			else if (string.IsNullOrEmpty(fileName))
			{
				fileName = GetNewFileNameForTemplate(targetFolder, extension);
			}
			SPListItem sPListItem = null;
			try
			{
				sPListItem = CommitFileToFolder(fileName, templateBytes, templateStream, targetFolder);
			}
			catch (Exception ex)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5252430u), ex);
				throw;
			}
			if (sPListItem != null)
			{
				sPReliabilityMonitor.Success();
				ULS.SendTraceTag(3991681u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "CreateDocument Success: created new document " + sPListItem.Name);
			}
			else if (templateBytes == null && templateStream == null)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6165401u), "CreateDocumentCore failed with null item created, template bytes/stream empty");
			}
			else
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5252432u), "CreateDocumentCore failed with null item created");
			}
			return sPListItem;
		}
		catch (Exception ex2)
		{
			if (ex2 is SPException)
			{
				SPException ex3 = ex2 as SPException;
				switch (ex3.ErrorCode)
				{
				case -2147023080:
				case -2130575282:
				case -2130245277:
				case -2130239147:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6354595u), ex2);
					break;
				case -2130575257:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6165402u), ex2);
					break;
				case -2147024738:
				case -2130245361:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6165403u), ex2);
					break;
				case -2147018894:
				case -2130245250:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6165404u), ex2);
					break;
				}
			}
			sPReliabilityMonitor.UnexpectedFailure(ex2);
			throw;
		}
	}

	[ClientCallableMethod(Name = "CreateDocumentFromTemplate")]
	internal SPListItem CreateDocument(string fileName, SPFolder targetFolder, string templateUrl)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("CreateDocumentFromTemplateURL", TaggingUtilities.ReserveTag(5252433u), TaggingUtilities.ReserveTag(5252437u), TaggingUtilities.ReserveTag(6165405u));
		try
		{
			if (targetFolder == null)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5252434u), "CreateDocument targetFolder is null");
				throw new ArgumentNullException("targetFolder");
			}
			if (targetFolder.ParentList.ID != ID)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5252435u), "CreateDocument targetFolder parentID is not current listID");
				throw new ArgumentException("targetFolder does not belong to the current list", "targetFolder");
			}
			if (string.IsNullOrEmpty(templateUrl))
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5252436u), "CreateDocument templateUrl is null");
				throw new ArgumentNullException("templateUrl");
			}
			ULS.SendTraceTag(3991682u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "CreateDocument Start: creating new document " + (string.IsNullOrEmpty(fileName) ? "<default file>" : fileName) + ", folder: " + targetFolder.Name + ", templateUrl: " + templateUrl);
			if (string.IsNullOrEmpty(fileName))
			{
				fileName = GetNewFileNameForTemplate(targetFolder, Path.GetExtension(templateUrl));
			}
			using Stream stream = ParentWeb.GetFileFromWeb(ParentWeb.GetServerRelativeUrlFromUrl(templateUrl)).OpenBinaryStream();
			SPListItem sPListItem = CommitFileToFolder(fileName, null, stream, targetFolder);
			if (sPListItem != null)
			{
				sPReliabilityMonitor.Success();
				ULS.SendTraceTag(3991683u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "CreateDocument Success: created new document " + sPListItem.Name);
			}
			else
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5252438u), "CreateDocumentFromTemplate newItem is not created.");
			}
			return sPListItem;
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6165406u), ex);
			throw;
		}
	}

	private SPListItem CommitFileToFolder(string fileName, byte[] fileContents, Stream stream, SPFolder targetFolder)
	{
		SPFileCollectionAddParameters sPFileCollectionAddParameters = new SPFileCollectionAddParameters();
		sPFileCollectionAddParameters.AutoCheckoutOnInvalidData = true;
		sPFileCollectionAddParameters.CheckRequiredFields = true;
		sPFileCollectionAddParameters.Overwrite = false;
		SPFile sPFile = null;
		if (fileContents != null)
		{
			sPFile = targetFolder.Files.Add(fileName, fileContents, sPFileCollectionAddParameters);
		}
		else if (stream != null)
		{
			sPFile = targetFolder.Files.Add(fileName, stream, sPFileCollectionAddParameters);
		}
		return sPFile?.Item;
	}

	private static string GetNewFileNameForTemplate(SPFolder folder, string templateExtension)
	{
		if (folder == null)
		{
			throw new ArgumentNullException("folder");
		}
		string name;
		switch (templateExtension)
		{
		case ".dotx":
		case ".docx":
			name = "WOPIDefaultName_Word";
			break;
		case ".xlsx":
			name = "WOPIDefaultName_Excel";
			break;
		case ".pptx":
			name = "WOPIDefaultName_PowerPoint";
			break;
		default:
			throw new ArgumentException("Unsupported template extension", templateExtension);
		}
		name = SPResource.GetString(CultureInfo.CurrentUICulture, name);
		ActionEntry actionEntryForTemplate = GetActionEntryForTemplate(templateExtension, null);
		string newFileExtension = GetNewFileExtension(actionEntryForTemplate, templateExtension);
		return folder.GetUniqueFilename(name + newFileExtension, string.Empty, string.Empty);
	}

	internal static ActionEntry GetActionEntryForTemplate(string extension, string progId)
	{
		List<ActionEntry> discoveryActionEntries = SPWOPIHost.DiscoveryActionEntries;
		WopiZone wOPIZone = SPWOPIHost.GetWOPIZone();
		return WopiOM.GetActionEntryForDocType(discoveryActionEntries, wOPIZone, WopiAction.EditNew, extension, progId);
	}

	internal static string GetNewFileExtension(ActionEntry entry, string templateExtension)
	{
		string text = string.Empty;
		if (entry == null)
		{
			ULS.SendTraceTag(5252439u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "GetNewFileExtension: the wac discovery ActionEntry is null for WopiHost Zone: {0} extension: {1}", SPWOPIHost.GetWOPIZone(), templateExtension);
		}
		else
		{
			text = (string.IsNullOrEmpty(entry.NewExtension) ? templateExtension : entry.NewExtension);
		}
		if (string.IsNullOrEmpty(text))
		{
			return null;
		}
		if (text[0] != '.')
		{
			return string.Format(CultureInfo.InvariantCulture, ".{0}", new object[1] { text });
		}
		return text;
	}

	internal string EnsureWnsNotification(Uri channel, string notificationId, uint expirationHours, out DateTime creationTime, out DateTime expirationTime)
	{
		if (string.IsNullOrWhiteSpace(notificationId))
		{
			notificationId = Guid.NewGuid().ToString("D");
		}
		SPWnsNotifcationMgr.EnsureNotificationChannel(this, channel, notificationId, expirationHours, out creationTime, out expirationTime);
		return notificationId;
	}

	internal bool ClearWnsNotification(string notificationId)
	{
		return SPWnsNotifcationMgr.ClearNotificationChannel(this, notificationId);
	}

	internal bool GetWnsNotification(string notificationId, out Uri channelUri, out DateTime creationTime, out DateTime expirationTime)
	{
		return SPWnsNotifcationMgr.GetNotificationChannel(this, notificationId, out channelUri, out creationTime, out expirationTime);
	}

	internal void LogByTemplate(ListUsageKind usageKind)
	{
		string text = null;
		string text2 = null;
		switch (BaseType)
		{
		case SPBaseType.GenericList:
			switch (BaseTemplate)
			{
			case SPListTemplateType.Categories:
			{
				string text6 = "Blog";
				switch (usageKind)
				{
				case ListUsageKind.ItemGet:
					text = text6 + "Passive";
					break;
				case ListUsageKind.ItemNew:
					text = text6 + "Active";
					break;
				case ListUsageKind.ItemRemove:
					text = text6 + "Active";
					break;
				case ListUsageKind.ItemSet:
					text = text6 + "Active";
					break;
				case ListUsageKind.ItemsGet:
					text = text6 + "Passive";
					break;
				case ListUsageKind.ItemsMove:
					text = text6 + "Passive";
					break;
				}
				break;
			}
			case SPListTemplateType.Comments:
			{
				string text5 = "Blog";
				switch (usageKind)
				{
				case ListUsageKind.ItemGet:
					text = text5 + "Passive";
					break;
				case ListUsageKind.ItemNew:
					text = text5 + "Active";
					break;
				case ListUsageKind.ItemRemove:
					text = text5 + "Active";
					break;
				case ListUsageKind.ItemSet:
					text = text5 + "Active";
					break;
				case ListUsageKind.ItemsGet:
					text = text5 + "Passive";
					break;
				case ListUsageKind.ItemsMove:
					text = text5 + "Passive";
					break;
				}
				break;
			}
			case SPListTemplateType.Posts:
			{
				string text4 = "Blog";
				switch (usageKind)
				{
				case ListUsageKind.ItemGet:
					text = text4 + "Passive";
					break;
				case ListUsageKind.ItemNew:
					text = text4 + "Active";
					break;
				case ListUsageKind.ItemRemove:
					text = text4 + "Active";
					break;
				case ListUsageKind.ItemSet:
					text = text4 + "Active";
					break;
				case ListUsageKind.ItemsGet:
					text = text4 + "Passive";
					break;
				case ListUsageKind.ItemsMove:
					text = text4 + "Passive";
					break;
				}
				break;
			}
			}
			break;
		case SPBaseType.DocumentLibrary:
		{
			SPListTemplateType baseTemplate = BaseTemplate;
			if (baseTemplate == SPListTemplateType.WebPageLibrary)
			{
				string text3 = "Wiki";
				switch (usageKind)
				{
				case ListUsageKind.ItemGet:
					text = text3 + "Passive";
					break;
				case ListUsageKind.ItemNew:
					text = text3 + "Active";
					break;
				case ListUsageKind.ItemRemove:
					text = text3 + "Active";
					break;
				case ListUsageKind.ItemSet:
					text = text3 + "Active";
					break;
				case ListUsageKind.ItemsGet:
					text = text3 + "Passive";
					break;
				case ListUsageKind.ItemsMove:
					text = text3 + "Passive";
					break;
				}
			}
			break;
		}
		}
		string text7 = "Content Management.Content." + ListTempateTypeFeatureName(BaseTemplate);
		switch (usageKind)
		{
		case ListUsageKind.ItemGet:
			text2 = text7 + ".Item.Get";
			break;
		case ListUsageKind.ItemNew:
			text2 = text7 + ".Item.New";
			break;
		case ListUsageKind.ItemRemove:
			text2 = text7 + ".Item.Remove";
			break;
		case ListUsageKind.ItemSet:
			text2 = text7 + ".Item.Set";
			break;
		case ListUsageKind.ItemsGet:
			text2 = text7 + ".Items.Get";
			break;
		case ListUsageKind.ItemsMove:
			text2 = text7 + ".Items.Move";
			break;
		}
		if (text != null)
		{
			SPUserEngagement.WriteLog(text);
		}
		if (text2 != null)
		{
			SPFeatureUseProvider.LogFeatureUse(text2);
		}
	}

	internal static string ListTempateTypeFeatureName(SPListTemplateType listTemplateType)
	{
		string text = null;
		return listTemplateType switch
		{
			SPListTemplateType.InvalidType => "InvalidList", 
			SPListTemplateType.NoListTemplate => "NoTemplateList", 
			SPListTemplateType.GenericList => "CustomList", 
			SPListTemplateType.DocumentLibrary => "Document.Library", 
			SPListTemplateType.Survey => "Survey.Responses", 
			SPListTemplateType.Links => "Link", 
			SPListTemplateType.Announcements => "Announcement", 
			SPListTemplateType.Contacts => "Contact", 
			SPListTemplateType.Events => "Calendar", 
			SPListTemplateType.Tasks => "Task", 
			SPListTemplateType.DiscussionBoard => "DiscussionBoard", 
			SPListTemplateType.PictureLibrary => "Picture.Library", 
			SPListTemplateType.DataSources => "Site.DataSources", 
			SPListTemplateType.WebTemplateCatalog => "WebTemplate.Catalog", 
			SPListTemplateType.UserInformation => "User", 
			SPListTemplateType.WebPartCatalog => "WebPart.Catalog", 
			SPListTemplateType.ListTemplateCatalog => "ListTemplate.Catalog", 
			SPListTemplateType.XMLForm => "XMLForm", 
			SPListTemplateType.MasterPageCatalog => "MasterPage.Catalog", 
			SPListTemplateType.NoCodeWorkflows => "Workflow.Declarative.Library", 
			SPListTemplateType.WorkflowProcess => "Workflow.CustomAction.Library", 
			SPListTemplateType.WebPageLibrary => "Wiki", 
			SPListTemplateType.CustomGrid => "CustomGrid.List", 
			SPListTemplateType.SolutionCatalog => "Site.SolutionCatalog", 
			SPListTemplateType.NoCodePublic => "Workflow.Declarative.Site.Library", 
			SPListTemplateType.ThemeCatalog => "Site.Theme.Catalog", 
			SPListTemplateType.DesignCatalog => "Design.Catalog", 
			SPListTemplateType.AppDataCatalog => "AppData.Catalog", 
			SPListTemplateType.DataConnectionLibrary => "DataConnection.Library", 
			SPListTemplateType.WorkflowHistory => "Workflow.History", 
			SPListTemplateType.GanttTasks => "Project.Tasks", 
			SPListTemplateType.HelpLibrary => "Help.Library", 
			SPListTemplateType.AccessRequest => "AccessRequest.List", 
			SPListTemplateType.TasksWithTimelineAndHierarchy => "TasksWithTimelineAndHierarchy.List", 
			SPListTemplateType.MaintenanceLogs => "MaintenanceLog.List", 
			SPListTemplateType.Meetings => "MeetingWorkspace.Series.List", 
			SPListTemplateType.Agenda => "MeetingWorkspace.Agenda.List", 
			SPListTemplateType.MeetingUser => "MeetingWorkspace.Attendee.List", 
			SPListTemplateType.Decision => "MeetingWorkspace.Decision.List", 
			SPListTemplateType.MeetingObjective => "MeetingWorkspace.Objective.List", 
			SPListTemplateType.TextBox => "MeetingWorkspace.TextBox.List", 
			SPListTemplateType.ThingsToBring => "MeetingWorkspace.ThingsToBring.List", 
			SPListTemplateType.HomePageLibrary => "MeetingWorkspace.Page.Library", 
			SPListTemplateType.Posts => "Blog.Post", 
			SPListTemplateType.Comments => "Blog.Comment", 
			SPListTemplateType.Categories => "Blog.Category", 
			SPListTemplateType.Facility => "GroupWorkSite.Facility", 
			SPListTemplateType.Whereabouts => "GroupWorkSite.Whereabouts", 
			SPListTemplateType.CallTrack => "GroupWorkSite.CallTrack", 
			SPListTemplateType.Circulation => "GroupWorkSite.Circulation", 
			SPListTemplateType.Timecard => "GroupWorkSite.Timecard", 
			SPListTemplateType.Holidays => "Holiday", 
			SPListTemplateType.IMEDic => "GroupWorkSite.IME.Dictionary", 
			SPListTemplateType.ExternalList => "External.List", 
			SPListTemplateType.MySiteDocumentLibrary => "PersonalSite.DocumentLibrary", 
			SPListTemplateType.IssueTracking => "IssueTracking", 
			SPListTemplateType.AdminTasks => "Administration.Task", 
			SPListTemplateType.HealthRules => "HealthAnalyzer.Rule", 
			SPListTemplateType.HealthReports => "HealthAnalyzer.Report", 
			SPListTemplateType.DeveloperSiteDraftApps => "DeveloperSites.DraftApp", 
			SPListTemplateType.AccessApp => "AccessApps", 
			_ => "UnknownList(" + listTemplateType.ToString("D") + ")", 
		};
	}

	[ClientCallable]
	internal string GetSpecialFolderUrl(SpecialFolderType type, bool bForceCreate, Guid existingFolderGuid)
	{
		SaveToOneDriveFailure saveToOneDriveFailure = SaveToOneDriveFailure.NoFailure;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SaveToOneDrive", TaggingUtilities.ReserveTag(6821463u), TaggingUtilities.ReserveTag(6821464u), TaggingUtilities.ReserveTag(6821465u));
		try
		{
			if (BaseTemplate != SPListTemplateType.MySiteDocumentLibrary)
			{
				ULS.SendTraceTag(6821466u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Unsupported List Template (ListTemplate = {0}). Only MySiteDocumentLibrary is supported.", BaseTemplate);
				saveToOneDriveFailure = SaveToOneDriveFailure.ListTemplateNotSupported;
				throw new InvalidOperationException("Unsupported List Template. Only MySiteDocumentLibrary is supported.");
			}
			SpecialFolderTypeInfo specialFolderTypeInfo = new SpecialFolderTypeInfo(type);
			ULS.SendTraceTag(6821467u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Fetching the {0} Folder in List [ParentWebUrl = {1}, ListId = {2}].", specialFolderTypeInfo.TypeName, ParentWeb.Url.ToString(), ID.ToString());
			bool flag = false;
			Guid result;
			if (!RootFolder.Properties.ContainsKey(specialFolderTypeInfo.FolderGuidPropertyName))
			{
				result = Guid.Empty;
			}
			else
			{
				Guid.TryParse(RootFolder.Properties[specialFolderTypeInfo.FolderGuidPropertyName].ToString(), out result);
			}
			if (result == Guid.Empty && existingFolderGuid != Guid.Empty)
			{
				result = existingFolderGuid;
			}
			if (result != Guid.Empty)
			{
				ULS.SendTraceTag(6821468u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Folder's UniqueId retrieved from the List (FolderUniqueId = {0}).", result.ToString());
				SPFolder folder = ParentWeb.GetFolder(result);
				if (folder.Exists)
				{
					ULS.SendTraceTag(6821469u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Folder with UniqueId {0} found in the List (FolderServerRelativeUrl = {1}).", result.ToString(), folder.ServerRelativeUrl.ToString());
					SPUserEngagement.WriteLog("SaveToOneDriveReturnFolder");
					return folder.ServerRelativeUrl;
				}
				ULS.SendTraceTag(6821470u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Folder with UniqueId {0} no longer exists in the List. Need to recreate the Folder.", result.ToString());
				flag = true;
			}
			else
			{
				ULS.SendTraceTag(6821471u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "No Folder UniqueId stored in the List. Need to create the Folder.");
			}
			if (!bForceCreate)
			{
				ULS.SendTraceTag(6821472u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "ForceCreate = {0}. Returning without creating the Folder.", bForceCreate.ToString());
				SPUserEngagement.WriteLog("SaveToOneDriveReturnEmpty");
				return string.Empty;
			}
			if (!EnableFolderCreation)
			{
				ULS.SendTraceTag(6821473u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Folder creation is disabled in the List.");
				saveToOneDriveFailure = SaveToOneDriveFailure.FolderCreationDisabled;
				string message = $"Can't create the {specialFolderTypeInfo.TypeName} Folder in this List right now.";
				throw new InvalidOperationException(message);
			}
			SPSite site = SPContext.Current.Site;
			SPUser owner = site.Owner;
			SPUser currentUser = SPContext.Current.Web.CurrentUser;
			if (currentUser == null || !currentUser.LoginName.Equals(owner.LoginName))
			{
				ULS.SendTraceTag(6821474u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Current User (UserLoginName = {0}) is not the Site Owner (SiteUrl = {1}, OwnerLoginName = {2}). Only the Site Owner can create the {3} Folder.", (currentUser == null) ? "Anonymous User" : currentUser.LoginName, site.Url, owner.LoginName, specialFolderTypeInfo.TypeName);
				saveToOneDriveFailure = SaveToOneDriveFailure.CurrentUserNotSiteOwner;
				string message2 = $"Current User is not the Site Owner. Only the Site Owner can create the {specialFolderTypeInfo.TypeName} Folder.";
				throw new InvalidOperationException(message2);
			}
			string uniqueFilename = RootFolder.GetUniqueFilename(specialFolderTypeInfo.FolderLocalizedName, string.Empty, string.Empty);
			SPFolder sPFolder = RootFolder.SubFolders.Add(uniqueFilename);
			sPFolder.Item.BreakRoleInheritance(copyRoleAssignments: false);
			RootFolder.Properties[specialFolderTypeInfo.FolderGuidPropertyName] = sPFolder.UniqueId.ToString();
			RootFolder.Update();
			ULS.SendTraceTag(6821475u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Created the {0} Folder (FolderName = {1}, FolderServerRelativeUrl = {2}, FolderUniqueId = {3}).", specialFolderTypeInfo.TypeName, sPFolder.Name, sPFolder.ServerRelativeUrl, sPFolder.UniqueId);
			if (flag)
			{
				SPUserEngagement.WriteLog("SaveToOneDriveRecreateAndReturnFolder");
			}
			else
			{
				SPUserEngagement.WriteLog("SaveToOneDriveCreateAndReturnFolder");
			}
			return sPFolder.ServerRelativeUrl;
		}
		catch (Exception ex)
		{
			if (ex is InvalidOperationException)
			{
				switch (saveToOneDriveFailure)
				{
				case SaveToOneDriveFailure.ListTemplateNotSupported:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6821504u), ex);
					break;
				case SaveToOneDriveFailure.FolderCreationDisabled:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6821505u), ex);
					break;
				case SaveToOneDriveFailure.CurrentUserNotSiteOwner:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6821506u), ex);
					break;
				}
			}
			sPReliabilityMonitor.UnexpectedFailure(ex);
			throw;
		}
	}

	[ClientCallable]
	internal string GetWebDavUrl(string sourceUrl)
	{
		string text = "";
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPList_GetWebDavUrl", TaggingUtilities.ReserveTag(7350159u), TaggingUtilities.ReserveTag(7350160u), TaggingUtilities.ReserveTag(7350161u), SPLogType.Diagnostic);
		if (Microsoft.SharePoint.Utilities.SPUtility.RemoveIETrustZoneEnabled(this) && !string.IsNullOrEmpty(sourceUrl))
		{
			SPSite site = ParentWeb.Site;
			Uri primaryUri = site.PrimaryUri;
			ULS.SendTraceTag(7685248u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "GetWebDavUrl - Site has primaryUri, {0}", primaryUri.AbsoluteUri);
			string text2 = ConstructWebDavHostName(primaryUri.AbsoluteUri);
			ULS.SendTraceTag(7685250u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "GetWebDavUrl - Constructed webDavHostName {0}", text2);
			if (!string.IsNullOrEmpty(text2))
			{
				List<SPSiteUrl> urls;
				try
				{
					urls = site.GetUrls();
				}
				catch (ArgumentException ex)
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7350162u), ex);
					throw;
				}
				sourceUrl = ParentWeb.GetWebRelativeUrlFromUrl(sourceUrl);
				text = SPUrlUtility.CombineUrl(text2, sourceUrl);
				Uri webDavUri = new Uri(text2);
				if (!urls.Exists((SPSiteUrl spSiteUrl) => spSiteUrl.Url.Equals(webDavUri)))
				{
					try
					{
						ULS.SendTraceTag(7935895u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "GetWebDavUrl - Setting url {0}", text2);
						site.SetWebDavUrl(webDavUri);
					}
					catch (ArgumentException ex2)
					{
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7350163u), ex2);
						throw;
					}
				}
				ULS.SendTraceTag(7685251u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "GetWebDavUrl - WebDavUrl to return {0}", text);
				sPReliabilityMonitor.Success();
				return text;
			}
			string message = "Site host name doesn't have 3 segments: " + primaryUri.AbsoluteUri;
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7350164u), message);
			throw new FormatException(message);
		}
		sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7350165u), $"Unexpected API access - url: {sourceUrl}, flightEnabled: {VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.RemoveIETrustZone).ToString()}");
		throw new NotSupportedException();
	}

	private string ConstructWebDavHostName(string hostName)
	{
		string result = "";
		string[] array = hostName.Split('.');
		if (array.Length == 3)
		{
			string[] array2;
			(array2 = array)[0] = array2[0] + ((BaseTemplate == SPListTemplateType.MySiteDocumentLibrary) ? "files" : "-files");
			result = string.Join(".", array);
		}
		return result;
	}

	internal Tuple<int, int, int> EnsureManagedIndexes()
	{
		ULS.SendTraceTag(5908499u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Start processing managed indexes for list [SiteID={0}, ListID={1}, IsDocLib={2}, ItemCount={3}, ViewCount={4}, IndexCount={5}].", ParentWeb.ID.ToString(), ID.ToString(), BaseType == SPBaseType.DocumentLibrary, ItemCount, Views.Count, FieldIndexes.Count);
		Dictionary<SPView, HashSet<SPField>> dictionary = new Dictionary<SPView, HashSet<SPField>>();
		bool flag = false;
		int num = 0;
		int item = 0;
		int item2 = 0;
		foreach (SPView view in Views)
		{
			HashSet<SPField> indexableFieldsFromQuery = view.GetIndexableFieldsFromQuery();
			if (indexableFieldsFromQuery.Count <= 0)
			{
				continue;
			}
			dictionary.Add(view, indexableFieldsFromQuery);
			bool flag2 = false;
			foreach (SPField item3 in indexableFieldsFromQuery)
			{
				if (item3.Indexed)
				{
					flag2 = true;
					break;
				}
			}
			if (!flag2)
			{
				flag = true;
			}
			num++;
		}
		if (!flag)
		{
			ULS.SendTraceTag(5908500u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "The list [SiteID={0}, ListID={1}, IsDocLib={2}, ItemCount={3}, ViewCount={4}, IndexCount={5}] has the latest indexes and we don't need to update it at this point.", ParentWeb.ID.ToString(), ID.ToString(), BaseType == SPBaseType.DocumentLibrary, ItemCount, Views.Count, FieldIndexes.Count);
			return new Tuple<int, int, int>(num, item, item2);
		}
		HashSet<SPField> indexableFields = CalculateManagedIndexes(dictionary);
		item = RemoveAutoIndexesForFields(indexableFields);
		item2 = AddAutoIndexesForFields(indexableFields);
		ULS.SendTraceTag(5908501u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Done with processing managed indexes for list [SiteID={0}, ListID={1}, IsDocLib={2}, ItemCount={3}, ViewCount={4}, IndexCount={5}].", ParentWeb.ID.ToString(), ID.ToString(), BaseType == SPBaseType.DocumentLibrary, ItemCount, Views.Count, FieldIndexes.Count);
		return new Tuple<int, int, int>(num, item, item2);
	}

	private HashSet<SPField> CalculateManagedIndexes(Dictionary<SPView, HashSet<SPField>> indexableFieldLists)
	{
		HashSet<SPField> hashSet = new HashSet<SPField>();
		while (indexableFieldLists != null && indexableFieldLists.Count > 0)
		{
			Dictionary<SPField, HashSet<SPView>> dictionary = new Dictionary<SPField, HashSet<SPView>>();
			foreach (KeyValuePair<SPView, HashSet<SPField>> indexableFieldList in indexableFieldLists)
			{
				foreach (SPField item in indexableFieldList.Value)
				{
					if (!dictionary.ContainsKey(item))
					{
						HashSet<SPView> value = new HashSet<SPView>();
						dictionary.Add(item, value);
					}
					dictionary[item].Add(indexableFieldList.Key);
				}
			}
			KeyValuePair<SPField, HashSet<SPView>> keyValuePair = dictionary.OrderByDescending((KeyValuePair<SPField, HashSet<SPView>> x) => x.Value.Count).First();
			hashSet.Add(keyValuePair.Key);
			foreach (SPView item2 in keyValuePair.Value)
			{
				if (indexableFieldLists.ContainsKey(item2))
				{
					indexableFieldLists.Remove(item2);
				}
			}
		}
		return hashSet;
	}

	private int RemoveAutoIndexesForFields(HashSet<SPField> indexableFields)
	{
		int num = FieldIndexes.Count;
		int num2 = 0;
		if (num == 0)
		{
			ULS.SendTraceTag(5908502u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "There is no indexes found for list [SiteID={0}, ListID={1}, IsDocLib={2}, ItemCount={3}, ViewCount={4}, IndexCount={5}] at this point and no managed indexed will be removed.", ParentWeb.ID.ToString(), ID.ToString(), BaseType == SPBaseType.DocumentLibrary, ItemCount, Views.Count, num);
			return num2;
		}
		if (indexableFields == null || indexableFields.Count == 0)
		{
			ULS.SendTraceTag(5908503u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "There is no indexable fields available for list [SiteID={0}, ListID={1}, IsDocLib={2}, ItemCount={3}, ViewCount={4}, IndexCount={5}] at this point and no managed indexed will be removed.", ParentWeb.ID.ToString(), ID.ToString(), BaseType == SPBaseType.DocumentLibrary, ItemCount, Views.Count, num);
			return num2;
		}
		SPFieldIndex[] array = new SPFieldIndex[num];
		FieldIndexes.CopyTo(array, 0);
		SPFieldIndex[] array2 = array;
		foreach (SPFieldIndex sPFieldIndex in array2)
		{
			SPField fieldById = Fields.GetFieldById(sPFieldIndex.GetField(0), bThrowException: true);
			if (fieldById.AutoIndexed && !indexableFields.Contains(fieldById))
			{
				sPFieldIndex.Delete();
				num--;
				num2++;
				ULS.SendTraceTag(5908504u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "The managed index [{0}] on field [ID={1}, Name={2}, Type={3}] for list [SiteID={4}, ListID={5}, IsDocLib={6}, ItemCount={7}, ViewCount={8}, IndexCount={9}] is no longer used and has been deleted.", sPFieldIndex.ToString(), fieldById.Id.ToString(), fieldById.Title, fieldById.Type.ToString(), ParentWeb.ID.ToString(), ID.ToString(), BaseType == SPBaseType.DocumentLibrary, ItemCount, Views.Count, num);
			}
		}
		return num2;
	}

	private int AddAutoIndexesForFields(HashSet<SPField> indexableFields)
	{
		int num = FieldIndexes.Count;
		int num2 = 0;
		if (indexableFields == null || indexableFields.Count == 0)
		{
			ULS.SendTraceTag(5908505u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "There is no indexable fields available for list [SiteID={0}, ListID={1}, IsDocLib={2}, ItemCount={3}, ViewCount={4}, IndexCount={5}] at this point and no managed indexed will be added.", ParentWeb.ID.ToString(), ID.ToString(), BaseType == SPBaseType.DocumentLibrary, ItemCount, Views.Count, num);
			return num2;
		}
		foreach (SPField indexableField in indexableFields)
		{
			if (!indexableField.Indexed)
			{
				if (num >= SPFieldIndexCollection.Capacity)
				{
					ULS.SendTraceTag(5908507u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "The total number of indexes is equal or larger than the limit [{0}] for list [SiteID={1}, ListID={2}, IsDocLib={3}, ItemCount={4}, ViewCount={5}, IndexCount={6}], so we cannot create new managed indexes at this point.", SPFieldIndexCollection.Capacity.ToString(), ParentWeb.ID.ToString(), ID.ToString(), BaseType == SPBaseType.DocumentLibrary, ItemCount, Views.Count, num);
					break;
				}
				FieldIndexes.Add(indexableField, autoIndexed: true);
				num++;
				num2++;
				ULS.SendTraceTag(5908506u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Added new managed index on field [ID={0}, Name={1}, Type={2}] for list [SiteID={3}, ListID={4}, IsDocLib={5}, ItemCount={6}, ViewCount={7}, IndexCount={8}].", indexableField.Id.ToString(), indexableField.Title, indexableField.Type.ToString(), ParentWeb.ID.ToString(), ID.ToString(), BaseType == SPBaseType.DocumentLibrary, ItemCount, Views.Count, num);
			}
		}
		return num2;
	}

	private void LogGetItemsEngagementEvents()
	{
		string eventName = "VisitedListOrLibrary";
		if (BaseTemplate == (SPListTemplateType)550)
		{
			eventName = "VisitedFollowedDocumentsLibrary";
		}
		if (SPContext.IsCurrentContextInitialized && SPContext.Current.ViewContext != null && SPContext.Current.ViewContext.View != null && SPContext.Current.ViewContext.View.BaseViewID == "54")
		{
			eventName = "VisitedSharedWithMe";
		}
		WriteListEngagementEvent(eventName);
	}

	private void WriteListEngagementEvent(string eventName)
	{
		if (this != null)
		{
			SPUserEngagement.WriteLog(eventName, new Dictionary<string, object>
			{
				{
					"WebTemplateId",
					(ParentWeb != null) ? ParentWeb.WebTemplateId : 0
				},
				{ "ListTemplateId", BaseTemplate }
			});
		}
	}
}
