using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web;
using System.Xml;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Mobile.WebControls;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint;

/// <summary>Represents a field in a list on a Windows SharePoint Services Web site. </summary>
[ClientCallableType(Name = "Field", ServerTypeId = "{C4121B04-0F57-4b1d-A145-D25426B16480}", FactoryType = typeof(SPObjectFactory), ObjectUrlPathPropertyName = "Microsoft.SharePoint.SPObjectUrlPath.GetUrlPath", ObjectIdentityPropertyName = "CanonicalId", EntityKeyPropertyNames = "Id", PatchUpdateMethodClientName = "Update", PutUpdateMethodClientName = "Update", DeleteMethodClientName = "DeleteObject", PublicServerStub = true, SampleUrl = "{apiroot}/web/lists({listid})/fields({fieldid})")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType(ForcePolymorphicForReturnTypes = true)]
public class SPField
{
	private enum InternalIndexableStatus
	{
		NotIndexable,
		LimitedIndexable,
		Indexable
	}

	private enum GlobalList
	{
		Lists,
		Docs,
		WebParts,
		ComMd,
		Webs,
		Workflow,
		WFTemp,
		Solutions,
		AppPrincipals,
		StorageMetrics
	}

	public enum ListItemMenuState
	{
		Allowed,
		Required,
		Prohibited
	}

	private const string DefaultValidationEcmaScript = "function(x){return 1}";

	internal const string c_fldRequired = "Required";

	internal const string c_fldProhibited = "Prohibited";

	private SPFieldCollection m_Fields;

	private XmlNode m_node;

	private int m_Index = -1;

	private string m_strInterName;

	internal string m_strTypeNameExternalData;

	private SPFieldTypeDefinition m_fieldTypeDefinition;

	private static Hashtable s_dictType;

	private static Hashtable s_dictGlobalLists;

	private string m_customization;

	private bool m_customizationIsSet;

	private bool m_customizationIsDirty;

	private SPSimpleItem m_customProperties;

	private object m_defaultValueTyped;

	private bool m_defaultValueTypedSet;

	private bool m_bPushdown;

	private string m_strTranslation;

	private int m_cUsage = -1;

	private bool m_isMigration;

	private SPUserResource m_titleResource;

	private SPUserResource m_descriptionResource;

	private Guid m_featureId = Guid.Empty;

	private Guid m_solutionId = Guid.Empty;

	private bool? isSpecialLookup = null;

	private bool? m_bLookupToStorageMetrics = null;

	private bool isXLVWPRendering;

	private bool isXLVWPConnection;

	private bool? isStrFileRef;

	private Guid m_Id = Guid.Empty;

	private bool m_bCmpIxStatusInit;

	private SPCompositeIndexableStatus m_statusCmpIx;

	private string m_strAuthoringInfo;

	private SPFieldType? m_type;

	private bool? m_bReadOnlyField;

	private bool? fListItemMenu;

	private ListItemMenuState fListItemMenuAllowed;

	private bool? fLinkToItem;

	private ListItemMenuState fLinkToItemAllowed;

	private bool? fCalloutMenu;

	private ListItemMenuState fCalloutMenuAllowed;

	private AssociationFieldInfo m_associnfoForBusinessDataOnly;

	private bool? hasJSonRenderer = null;

	private Dictionary<string, object> m_fieldSchema;

	private string m_jsLink;

	private bool m_bInstalledProperly = true;

	private static Regex s_regexCalcToken = new Regex("([\\p{L}\\p{N}\\p{M}_\\$'\\\\]([\\p{L}\\p{N}\\p{M}.\\\\\"#'!\\$_\\[\\]]|[\\P{Cn}-[\\u0000-\\u00FE]])*|\"[^\"]*\"|\\[[^\\]]*\\])", RegexOptions.ExplicitCapture | RegexOptions.CultureInvariant);

	/// <summary>Gets an <see cref="T:Microsoft.SharePoint.SPFieldTypeDefinition" /> object that represents the field type definition for the field.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFieldTypeDefinition" /> object that represents the field type definition.</returns>
	public SPFieldTypeDefinition FieldTypeDefinition
	{
		get
		{
			if (m_fieldTypeDefinition == null)
			{
				m_fieldTypeDefinition = GetFieldTypeDefinitionForType(Fields, TypeAsString);
				if (m_fieldTypeDefinition == null)
				{
					string argumentName = SPResource.GetString("InvalidFieldType", TypeAsString);
					SPUtility.ThrowArgumentExceptionWithTraceTag(1651389750u, ULSCat.msoulscat_WSS_General, argumentName, typeof(ArgumentException));
				}
			}
			return m_fieldTypeDefinition;
		}
	}

	internal bool IsTaxField
	{
		get
		{
			if (!TypeAsString.Equals("TaxonomyFieldType", StringComparison.OrdinalIgnoreCase))
			{
				return TypeAsString.Equals("TaxonomyFieldTypeMulti", StringComparison.OrdinalIgnoreCase);
			}
			return true;
		}
	}

	private SPChunked2DObjectArray FieldsSA
	{
		get
		{
			if (HasExternalDataSource)
			{
				SPExternalList.ThrowNotSupportedExceptionForProperty("FieldsSA", fInPropertyGetter: true, GetType());
			}
			if (Fields.IsDirty)
			{
				Fields.Undirty(bGetFullXML: false);
				m_node = null;
				m_Index = Fields.GetIndexForInternalName(m_strInterName);
			}
			return Fields.FieldsSafeArray;
		}
	}

	private object[] FieldsSAFullXML
	{
		get
		{
			if (Fields.IsDirty || Fields.FieldsSafeArrayFullXML == null)
			{
				Fields.Undirty(bGetFullXML: true);
				m_node = null;
				m_Index = Fields.GetIndexForInternalName(m_strInterName);
			}
			return Fields.FieldsSafeArrayFullXML;
		}
	}

	internal Guid FeatureId
	{
		set
		{
			m_featureId = value;
		}
	}

	internal Guid SolutionId
	{
		set
		{
			m_solutionId = value;
		}
	}

	internal XmlNode Node
	{
		get
		{
			if (m_strInterName == null)
			{
				return m_node;
			}
			if (m_node == null)
			{
				object[] fieldsSAFullXML = FieldsSAFullXML;
				if (fieldsSAFullXML != null)
				{
					string text = (string)fieldsSAFullXML[m_Index];
					XmlDocument xmlDocument = new XmlDocument();
					try
					{
						using XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(text));
						xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
						xmlDocument.Load(xmlTextReader);
					}
					catch (Exception)
					{
						using XmlTextReader xmlTextReader2 = new XmlTextReader(new StringReader(SPStringUtility.RemoveControlChars(text)));
						xmlTextReader2.DtdProcessing = DtdProcessing.Prohibit;
						xmlDocument.Load(xmlTextReader2);
					}
					m_node = xmlDocument.DocumentElement;
					OnInitFieldNode();
				}
			}
			return m_node;
		}
	}

	internal XmlNode NodeLocalized
	{
		get
		{
			string text = null;
			XmlNode result = null;
			if (HasExternalDataSource)
			{
				StringBuilder stringBuilder = new StringBuilder();
				using (XmlTextWriter xtw = new XmlTextWriter(new StringWriter(stringBuilder, CultureInfo.InvariantCulture)))
				{
					SPExternalList.GenerateFieldSchemaXml(this, xtw);
				}
				text = stringBuilder.ToString();
			}
			else
			{
				text = Fields.Web.Request.LocalizeText(SchemaXmlWithResourceTokens, (uint)Fields.Web.UICulture.LCID, "core", fIsXml: true);
			}
			if (!string.IsNullOrEmpty(text))
			{
				XmlDocument xmlDocument = new XmlDocument();
				try
				{
					using XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(text));
					xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
					xmlDocument.Load(xmlTextReader);
				}
				catch (Exception)
				{
					using XmlTextReader xmlTextReader2 = new XmlTextReader(new StringReader(SPStringUtility.RemoveControlChars(text)));
					xmlTextReader2.DtdProcessing = DtdProcessing.Prohibit;
					xmlDocument.Load(xmlTextReader2);
				}
				result = xmlDocument.DocumentElement;
			}
			return result;
		}
	}

	internal SPFieldCollection Fields => m_Fields;

	private SPWeb Web => Fields.Web;

	/// <summary>Gets the display name of the field type.</summary>
	/// <returns>A string that contains the display name of the field type.</returns>
	[ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotEmpty)]
	[ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public virtual string TypeDisplayName
	{
		get
		{
			try
			{
				return FieldTypeDefinition.TypeDisplayName;
			}
			catch (ArgumentException)
			{
				return TypeAsString;
			}
		}
	}

	/// <summary>Gets or sets the XPath expression to the field.</summary>
	/// <returns>A string that contains the XPath expression.</returns>
	public string XPath
	{
		get
		{
			if (HasExternalDataSource)
			{
				return null;
			}
			return GetFieldAttributeValue("Node");
		}
		set
		{
			if (HasExternalDataSource)
			{
				if (!string.IsNullOrEmpty(value))
				{
					SPExternalList.ThrowNotSupportedValueForSetter("XPath", value, GetType());
				}
			}
			else
			{
				SetFieldAttributeValue("Node", value);
			}
		}
	}

	internal bool LimitLength { get; set; }

	/// <summary>Gets or sets the aggregation function for the field.</summary>
	/// <returns>A string that contains the aggregation function.</returns>
	public string AggregationFunction
	{
		get
		{
			if (HasExternalDataSource)
			{
				return null;
			}
			return GetFieldAttributeValue("Aggregation");
		}
		set
		{
			if (HasExternalDataSource)
			{
				if (!string.IsNullOrEmpty(value))
				{
					SPExternalList.ThrowNotSupportedValueForSetter("AggregationFunction", value, GetType());
				}
			}
			else
			{
				SetFieldAttributeValue("Aggregation", value);
			}
		}
	}

	/// <summary>Gets or sets an alternative document processing instruction in which the column value is stored for documents of the specified content type.</summary>
	/// <returns>A string that contains the alternate document processing instruction. </returns>
	public string PrimaryPITarget
	{
		get
		{
			if (HasExternalDataSource)
			{
				return null;
			}
			return GetFieldAttributeValue("PrimaryPITarget");
		}
		set
		{
			if (HasExternalDataSource)
			{
				if (!string.IsNullOrEmpty(value))
				{
					SPExternalList.ThrowNotSupportedValueForSetter("PrimaryPITarget", value, GetType());
				}
			}
			else
			{
				SetFieldAttributeValue("PrimaryPITarget", value);
			}
		}
	}

	/// <summary>Gets or sets an alternate attribute in the document processing instruction, specified by the <see cref="P:Microsoft.SharePoint.SPField.PrimaryPITarget" /> property, that is used as the column value in property promotion and demotion in XML documents.</summary>
	/// <returns>A string that contains the alternate attribute in the document processing instruction that is used as the column value.</returns>
	public string PrimaryPIAttribute
	{
		get
		{
			if (HasExternalDataSource)
			{
				return null;
			}
			return GetFieldAttributeValue("PrimaryPIAttribute");
		}
		set
		{
			if (HasExternalDataSource)
			{
				if (!string.IsNullOrEmpty(value))
				{
					SPExternalList.ThrowNotSupportedValueForSetter("PrimaryPIAttribute", value, GetType());
				}
			}
			else
			{
				SetFieldAttributeValue("PrimaryPIAttribute", value);
			}
		}
	}

	/// <summary>Gets or sets the document processing instruction in which the column value is stored in documents of the specified content type, which is used for property promotion and demotion in XML documents.</summary>
	/// <returns>A string that contains the document processing instruction in which the column value is stored.</returns>
	public string PITarget
	{
		get
		{
			if (HasExternalDataSource)
			{
				return null;
			}
			return GetFieldAttributeValue("PITarget");
		}
		set
		{
			if (HasExternalDataSource)
			{
				if (!string.IsNullOrEmpty(value))
				{
					SPExternalList.ThrowNotSupportedValueForSetter("PITarget", value, GetType());
				}
			}
			else
			{
				SetFieldAttributeValue("PITarget", value);
			}
		}
	}

	/// <summary>Gets or sets the attribute in the document processing instruction (specified by the <see cref="P:Microsoft.SharePoint.SPField.PITarget" /> property) that is used as the column value for property promotion and demotion in XML documents.</summary>
	/// <returns>A string that contains the attribute that is used as the column value.</returns>
	public string PIAttribute
	{
		get
		{
			if (HasExternalDataSource)
			{
				return null;
			}
			return GetFieldAttributeValue("PIAttribute");
		}
		set
		{
			if (HasExternalDataSource)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("PIAttribute", value, GetType());
			}
			else
			{
				SetFieldAttributeValue("PIAttribute", value);
			}
		}
	}

	/// <summary>Gets the description of the field.</summary>
	/// <returns>A string that contains the field description.</returns>
	[ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotEmpty)]
	[ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string TypeShortDescription
	{
		get
		{
			try
			{
				return FieldTypeDefinition.TypeShortDescription;
			}
			catch (ArgumentException)
			{
				return TypeAsString;
			}
		}
	}

	/// <summary>Gets the value type of the field when the field type has its own value type.</summary>
	/// <returns>A System.Type object that represents the value type.</returns>
	public virtual Type FieldValueType
	{
		get
		{
			SPFieldType type = Type;
			if (type == SPFieldType.Guid)
			{
				return typeof(Guid);
			}
			return null;
		}
	}

	/// <summary>Gets the field type control that is used to render the field in Display, Edit, and New forms, as well as in data form Web Parts or pages that use field controls.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebControls.BaseFieldControl" /> object that represents the control.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public virtual BaseFieldControl FieldRenderingControl => null;

	/// <summary>Gets the mobile field type control that is used to render the field in Display, Edit, and New forms, data form Web Parts, or any pages that use field controls in mobile applications.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl" /> object that represents the control.</returns>
	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public virtual Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl FieldRenderingMobileControl => null;

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public virtual Microsoft.SharePoint.Mobile.WebControls.SPMobileBaseFieldControl FieldRenderingMobileWebControl => null;

	/// <summary>Gets the parent list that contains the field. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the parent list.</returns>
	public SPList ParentList => Fields.List;

	internal bool IsLookupToDocsField
	{
		get
		{
			if (isSpecialLookup.HasValue)
			{
				return isSpecialLookup.Value;
			}
			isSpecialLookup = SPListItem.IsLookupToDocsField(InternalName);
			return isSpecialLookup.Value;
		}
	}

	internal bool IsLookupStorageMetricsList
	{
		get
		{
			if (!m_bLookupToStorageMetrics.HasValue)
			{
				SPFieldLookup sPFieldLookup = this as SPFieldLookup;
				m_bLookupToStorageMetrics = sPFieldLookup != null && (sPFieldLookup.LookupList == "StorageMetrics" || (sPFieldLookup.LookupListAttribute == "Docs" && sPFieldLookup.LookupListInternal == "StorageMetrics"));
			}
			return m_bLookupToStorageMetrics.Value;
		}
	}

	private bool IsLookupToGlobalList
	{
		get
		{
			if (s_dictGlobalLists == null)
			{
				Hashtable hashtable = new Hashtable();
				Array names = Enum.GetNames(typeof(GlobalList));
				foreach (string item in names)
				{
					hashtable[item] = string.Empty;
				}
				Interlocked.CompareExchange(ref s_dictGlobalLists, hashtable, null);
			}
			string fieldAttributeValue = GetFieldAttributeValue("List");
			if (!string.IsNullOrEmpty(fieldAttributeValue) && s_dictGlobalLists.ContainsKey(fieldAttributeValue))
			{
				return true;
			}
			return false;
		}
	}

	internal bool MustFetchByDefault
	{
		get
		{
			string fieldAttributeValue = GetFieldAttributeValue("List");
			if (!string.IsNullOrEmpty(fieldAttributeValue) && fieldAttributeValue != GlobalList.Docs.ToString())
			{
				return false;
			}
			return true;
		}
	}

	public bool DefaultListField
	{
		get
		{
			if (HasExternalDataSource)
			{
				return false;
			}
			return GetFieldBoolValue("DefaultListField");
		}
	}

	internal bool IsDateTimeField
	{
		get
		{
			if (this is SPFieldLookup sPFieldLookup)
			{
				SPWeb curWeb = ((ParentList != null) ? ParentList.ParentWeb : SPControl.GetContextWeb(HttpContext.Current));
				SPField showField = sPFieldLookup.GetShowField(curWeb, sPFieldLookup.LookupField);
				if (showField is SPFieldDateTime)
				{
					return true;
				}
			}
			if (Type != SPFieldType.DateTime)
			{
				if (this is SPFieldCalculated)
				{
					return (this as SPFieldCalculated).OutputType == SPFieldType.DateTime;
				}
				return false;
			}
			return true;
		}
	}

	internal string TypeAsKnownString
	{
		get
		{
			if (Type != SPFieldType.Invalid || CAMLRendering)
			{
				return TypeAsString;
			}
			return FieldTypeDefinition.BaseRenderingTypeName;
		}
	}

	internal bool IsXLVWPRendering
	{
		get
		{
			return isXLVWPRendering;
		}
		set
		{
			isXLVWPRendering = value;
		}
	}

	internal bool IsXLVWPGroupRendering { get; set; }

	internal bool IsXLVWPConnection
	{
		get
		{
			return isXLVWPConnection;
		}
		set
		{
			isXLVWPConnection = value;
		}
	}

	internal bool IsFormRendering { get; set; }

	internal bool IsStrFileRef
	{
		get
		{
			if (isStrFileRef.HasValue)
			{
				return isStrFileRef.Value;
			}
			isStrFileRef = InternalName == "FileRef" || InternalName == "FileDirRef";
			return isStrFileRef.Value;
		}
	}

	/// <summary>Gets the internal name that is used for the field. </summary>
	/// <returns>A string that contains the internal name.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string InternalName => m_strInterName;

	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string EntityPropertyName => SPListItemEntityMetadata.GetEntityPropertyName(this);

	/// <summary>Gets the GUID of the field.</summary>
	/// <returns>A System.Guid object that contains the GUID.</returns>
	[ClientCallable]
	public Guid Id
	{
		get
		{
			if (object.Equals(m_Id, Guid.Empty) && !HasExternalDataSource)
			{
				string fieldAttributeValue = GetFieldAttributeValue("ID", 1);
				if (!string.IsNullOrEmpty(fieldAttributeValue))
				{
					m_Id = new Guid(fieldAttributeValue);
				}
			}
			return m_Id;
		}
	}

	internal string CanonicalId => SPObjectFactory.GetFieldCanonicalId(this);

	/// <summary>Gets or sets a Boolean value that specifies whether the field is indexed.</summary>
	/// <returns>true to specify that the field is indexed; otherwise, false.</returns>
	[ClientCallable]
	public virtual bool Indexed
	{
		get
		{
			if (HasExternalDataSource)
			{
				return false;
			}
			return GetFieldBoolValue("Indexed");
		}
		set
		{
			SetFieldIndexedValues(value, bAutoIndexed: false);
		}
	}

	[ClientCallable]
	internal bool AutoIndexed
	{
		get
		{
			if (HasExternalDataSource)
			{
				return false;
			}
			return GetFieldBoolValue("AutoIndexed");
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the field can be crawled by a search engine.</summary>
	/// <returns>true to specify that the field can be crawled; otherwise, false.</returns>
	public virtual bool NoCrawl
	{
		get
		{
			if (HasExternalDataSource)
			{
				return true;
			}
			return GetFieldBoolValue("NoCrawl");
		}
		set
		{
			if (HasExternalDataSource)
			{
				if (!value)
				{
					SPExternalList.ThrowNotSupportedValueForSetter("NoCrawl", value, GetType());
				}
			}
			else
			{
				SetFieldBoolValue("NoCrawl", value);
			}
		}
	}

	public bool Indexable
	{
		get
		{
			InternalIndexableStatus internalIndexableStatus = CanIndex(bComposite: false);
			return internalIndexableStatus != InternalIndexableStatus.NotIndexable;
		}
	}

	public SPCompositeIndexableStatus CompositeIndexable
	{
		get
		{
			if (!m_bCmpIxStatusInit)
			{
				switch (CanIndex(bComposite: true))
				{
				case InternalIndexableStatus.NotIndexable:
					m_statusCmpIx = SPCompositeIndexableStatus.NotCompositeIndexable;
					break;
				case InternalIndexableStatus.LimitedIndexable:
					m_statusCmpIx = SPCompositeIndexableStatus.AsLastFieldInIndex;
					break;
				default:
					m_statusCmpIx = SPCompositeIndexableStatus.AsAnyFieldInIndex;
					break;
				}
				m_bCmpIxStatusInit = true;
			}
			return m_statusCmpIx;
		}
	}

	[ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.Custom, Value = "The value can not be set to FALSE for the built-in fields or for the site columns")]
	[ClientCallable]
	public bool EnforceUniqueValues
	{
		get
		{
			string text = null;
			if (!HasExternalDataSource)
			{
				text = GetFieldAttributeValue("EnforceUniqueValues");
			}
			if (text == "TRUE")
			{
				return true;
			}
			return false;
		}
		[ClientCallableExceptionConstraint(FixedId = "1", Condition = "If the list has an external data source and tying to set UCC to true", ErrorType = typeof(NotSupportedException))]
		set
		{
			if (HasExternalDataSource)
			{
				if (value)
				{
					SPExternalList.ThrowNotSupportedValueForSetter("EnforceUniqueValues", value, GetType());
				}
			}
			else
			{
				SetFieldBoolValue("EnforceUniqueValues", value);
			}
		}
	}

	internal bool CanValidate
	{
		get
		{
			switch (Type)
			{
			case SPFieldType.Integer:
			case SPFieldType.Text:
			case SPFieldType.DateTime:
			case SPFieldType.Choice:
			case SPFieldType.Number:
			case SPFieldType.Currency:
				return true;
			default:
				return false;
			}
		}
	}

	/// <summary>Gets the descriptive string that is used in pages for editing fields to identify the field and its purpose. </summary>
	/// <returns>A string that contains the description.</returns>
	public string AuthoringInfo
	{
		get
		{
			if (HasExternalDataSource)
			{
				return null;
			}
			if (m_strAuthoringInfo == null)
			{
				string fieldAttributeValue = GetFieldAttributeValue("AuthoringInfo");
				m_strAuthoringInfo = SPUtility.GetLocalizedString(fieldAttributeValue, "core", (uint)CultureInfo.CurrentUICulture.LCID);
			}
			return m_strAuthoringInfo;
		}
	}

	internal string TitleAttribute => GetFieldAttributeValue("DisplayName", 3);

	private CultureInfo ScopeWebCulture
	{
		get
		{
			if (ParentList != null || Scope == Web.ServerRelativeUrl)
			{
				return Web.UICulture;
			}
			if (SPContext.Current != null && SPContext.Current.ScopeWebs.ContainsKey(Scope))
			{
				return SPContext.Current.ScopeWebs[Scope].UICulture;
			}
			using SPWeb sPWeb = Web.Site.OpenWeb(Scope);
			if (SPContext.Current != null)
			{
				SPContext.Current.ScopeWebs[Scope] = sPWeb;
			}
			return sPWeb.UICulture;
		}
	}

	/// <summary>Gets or sets the display name for the field. </summary>
	/// <returns>A string that contains the display name.</returns>
	[ClientCallable]
	public string Title
	{
		get
		{
			string text = null;
			if (TitleResource == null || CultureInfo.CurrentUICulture.LCID == ScopeWebCulture.LCID)
			{
				text = ((!HasExternalDataSource) ? GetFieldAttributeValue("DisplayName", 3) : SPExternalList.GetSPFieldDisplayName(this));
				if (!string.IsNullOrEmpty(text) && text.StartsWith("$Resources", StringComparison.Ordinal))
				{
					text = SPUtility.GetLocalizedString(text, "core", (uint)CultureInfo.CurrentUICulture.LCID);
				}
			}
			else
			{
				text = TitleResource.Value;
			}
			return text;
		}
		set
		{
			if (Title.Equals(value, StringComparison.Ordinal))
			{
				return;
			}
			bool flag = false;
			if (TitleResource != null)
			{
				flag = value.StartsWith("$Resources", StringComparison.Ordinal);
				if (flag)
				{
					TitleResource.ResxResourceId = value;
				}
				else
				{
					TitleResource.Value = value;
				}
			}
			if (flag || CultureInfo.CurrentUICulture.LCID == ScopeWebCulture.LCID)
			{
				SetFieldAttributeValue("DisplayName", value);
			}
			else if (TitleResource != null)
			{
				SetFieldAttributeValue("DisplayName", TitleResource.GetValueForUICulture(ScopeWebCulture));
			}
		}
	}

	[ClientCallable]
	public SPUserResource TitleResource
	{
		get
		{
			if (HasExternalDataSource)
			{
				return null;
			}
			if (m_titleResource == null && !string.IsNullOrEmpty(InternalName))
			{
				string fieldAttributeValue = GetFieldAttributeValue("DisplayName", 3);
				string resxResource = null;
				bool flag = false;
				SPWeb sPWeb;
				if (ParentList != null || Scope == Web.ServerRelativeUrl)
				{
					sPWeb = Web;
				}
				else if (SPContext.Current != null && SPContext.Current.ScopeWebs.ContainsKey(Scope))
				{
					sPWeb = SPContext.Current.ScopeWebs[Scope];
				}
				else
				{
					sPWeb = Web.Site.OpenWeb(Scope);
					flag = true;
					if (SPContext.Current != null)
					{
						SPContext.Current.ScopeWebs[Scope] = sPWeb;
					}
				}
				if (CultureInfo.CurrentUICulture.LCID == sPWeb.UICulture.LCID || (!string.IsNullOrEmpty(fieldAttributeValue) && fieldAttributeValue.StartsWith("$Resources", StringComparison.Ordinal)))
				{
					resxResource = fieldAttributeValue;
					fieldAttributeValue = SPUtility.GetLocalizedString(resxResource, "core", (uint)sPWeb.UICulture.LCID);
					if (Fields.List != null)
					{
						m_titleResource = new SPUserResource("_FieldTitle" + InternalName, fieldAttributeValue, SPResourceType.SingleLine, Fields.List, resxResource, sPWeb.UICulture);
					}
					else
					{
						m_titleResource = new SPUserResource("_FieldTitle" + InternalName, fieldAttributeValue, SPResourceType.SingleLine, sPWeb, resxResource, sPWeb.UICulture);
					}
				}
				else
				{
					if (string.IsNullOrEmpty(fieldAttributeValue))
					{
						ULS.SendTraceTag(1664573813u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "The following field doesn't have a localized display name.  A blank value will be used instead: {0}", InternalName);
					}
					if (Fields.List != null)
					{
						m_titleResource = Fields.List.UserResources["_FieldTitle" + InternalName];
					}
					else
					{
						m_titleResource = sPWeb.UserResources["_FieldTitle" + InternalName];
					}
					if (m_titleResource == null)
					{
						if (Fields.List != null)
						{
							m_titleResource = new SPUserResource("_FieldTitle" + InternalName, fieldAttributeValue, SPResourceType.SingleLine, Fields.List, resxResource, sPWeb.UICulture);
						}
						else
						{
							m_titleResource = new SPUserResource("_FieldTitle" + InternalName, fieldAttributeValue, SPResourceType.SingleLine, sPWeb, resxResource, sPWeb.UICulture);
						}
					}
				}
				if (flag)
				{
					sPWeb.Close();
					sPWeb = null;
				}
			}
			return m_titleResource;
		}
	}

	[ClientCallable]
	public SPUserResource DescriptionResource
	{
		get
		{
			if (HasExternalDataSource)
			{
				return null;
			}
			if (m_descriptionResource == null && !string.IsNullOrEmpty(InternalName))
			{
				string fieldAttributeValueNotNull = GetFieldAttributeValueNotNull("Description");
				string resxResource = null;
				bool flag = false;
				SPWeb sPWeb;
				if (ParentList != null || Scope == Web.ServerRelativeUrl)
				{
					sPWeb = Web;
				}
				else
				{
					sPWeb = Web.Site.OpenWeb(Scope);
					flag = true;
				}
				if (CultureInfo.CurrentUICulture.LCID == sPWeb.UICulture.LCID || (!string.IsNullOrEmpty(fieldAttributeValueNotNull) && fieldAttributeValueNotNull.StartsWith("$Resources", StringComparison.Ordinal)))
				{
					resxResource = fieldAttributeValueNotNull;
					fieldAttributeValueNotNull = SPUtility.GetLocalizedString(resxResource, "core", (uint)sPWeb.UICulture.LCID);
					if (Fields.List != null)
					{
						m_descriptionResource = new SPUserResource("_FieldDesc" + InternalName, fieldAttributeValueNotNull, SPResourceType.MultiLine, Fields.List, resxResource, sPWeb.UICulture);
					}
					else
					{
						m_descriptionResource = new SPUserResource("_FieldDesc" + InternalName, fieldAttributeValueNotNull, SPResourceType.MultiLine, sPWeb, resxResource, sPWeb.UICulture);
					}
				}
				else
				{
					if (string.IsNullOrEmpty(fieldAttributeValueNotNull))
					{
						ULS.SendTraceTag(1714517092u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "The following field doesn't have a localized display name.  A blank value will be used instead: {0}", InternalName);
					}
					if (Fields.List != null)
					{
						m_descriptionResource = Fields.List.UserResources["_FieldDesc" + InternalName];
					}
					else
					{
						m_descriptionResource = sPWeb.UserResources["_FieldDesc" + InternalName];
					}
					if (m_descriptionResource == null)
					{
						if (Fields.List != null)
						{
							m_descriptionResource = new SPUserResource("_FieldDesc" + InternalName, fieldAttributeValueNotNull, SPResourceType.MultiLine, Fields.List, resxResource, sPWeb.UICulture);
						}
						else
						{
							m_descriptionResource = new SPUserResource("_FieldDesc" + InternalName, fieldAttributeValueNotNull, SPResourceType.MultiLine, sPWeb, resxResource, sPWeb.UICulture);
						}
					}
				}
				if (flag)
				{
					sPWeb.Close();
					sPWeb = null;
				}
			}
			return m_descriptionResource;
		}
	}

	/// <summary>Gets or sets the description for a field. </summary>
	/// <returns>A string that contains the description.</returns>
	[ClientCallable]
	public string Description
	{
		get
		{
			string text;
			if (DescriptionResource == null || CultureInfo.CurrentUICulture.LCID == ScopeWebCulture.LCID)
			{
				text = ((!HasExternalDataSource) ? GetFieldAttributeValueNotNull("Description") : string.Empty);
				if (!string.IsNullOrEmpty(text) && text.StartsWith("$Resources", StringComparison.Ordinal))
				{
					text = SPUtility.GetLocalizedString(text, "core", (uint)CultureInfo.CurrentUICulture.LCID);
				}
			}
			else
			{
				text = DescriptionResource.Value;
			}
			return text;
		}
		set
		{
			if (Description.Equals(value, StringComparison.Ordinal))
			{
				return;
			}
			bool flag = false;
			if (DescriptionResource != null)
			{
				flag = value.StartsWith("$Resources", StringComparison.Ordinal);
				if (flag)
				{
					DescriptionResource.ResxResourceId = value;
				}
				else
				{
					DescriptionResource.Value = value;
				}
			}
			if (flag || CultureInfo.CurrentUICulture.LCID == ScopeWebCulture.LCID)
			{
				if (string.IsNullOrEmpty(value))
				{
					RemoveFieldAttributeValue("Description");
				}
				else
				{
					SetFieldAttributeValue("Description", value);
				}
			}
			else if (DescriptionResource != null)
			{
				SetFieldAttributeValue("Description", DescriptionResource.GetValueForUICulture(ScopeWebCulture));
			}
		}
	}

	/// <summary>Gets or sets the internal name of a field to which the current field is related.</summary>
	/// <returns>A string that contains the name of the field to which the current field is related.</returns>
	public string RelatedField
	{
		get
		{
			string result = null;
			if (HasExternalDataSource)
			{
				if (this is SPBusinessDataField sPBusinessDataField)
				{
					result = sPBusinessDataField.InternalName.Replace("bdil_", "bdilid_");
				}
			}
			else
			{
				result = GetFieldAttributeValue("RelatedField");
			}
			return result;
		}
		set
		{
			if (HasExternalDataSource)
			{
				SPExternalList.ThrowNotSupportedExceptionForProperty("RelatedField", fInPropertyGetter: false, GetType());
			}
			SetFieldAttributeValue("RelatedField", value);
		}
	}

	/// <summary>Gets or sets the column group to which the field belongs.</summary>
	/// <returns>A string that specifies the group of site columns. Default column groups that are used in Windows SharePoint Services include the following:Base ColumnsCore Contact and Calendar ColumnsCore Document ColumnsCore Task and Issue ColumnsCustom ColumnsExtended Columns_HiddenPicture Columns</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 128)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string Group
	{
		get
		{
			if (HasExternalDataSource)
			{
				return null;
			}
			string fieldAttributeValue = GetFieldAttributeValue("Group");
			if (fieldAttributeValue == null || fieldAttributeValue.Length == 0)
			{
				return SPResource.GetString(CultureInfo.CurrentUICulture, "CustomColumnsGroup");
			}
			return SPUtility.GetLocalizedString(fieldAttributeValue, "core", (uint)CultureInfo.CurrentUICulture.LCID);
		}
		[ClientCallableExceptionConstraint(FixedId = "SPField_Exception_Group_Setter_HasExternalDataSource", ErrorType = typeof(NotSupportedException), Condition = "If this field belongs to a list that has an external data source.")]
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			if (HasExternalDataSource)
			{
				SPExternalList.ThrowNotSupportedExceptionForProperty("Group", fInPropertyGetter: false, GetType());
			}
			value = value.Trim();
			if (value.Length > 128)
			{
				throw new SPException(SPResource.GetString("StringValueTooLong", 128));
			}
			SetFieldAttributeValue("Group", value);
		}
	}

	/// <summary>Gets a preview value of field data for a design-time view of the field control in Display and Edit modes when there is no list item data associated with the field.</summary>
	/// <returns>An object that represents a preview value of field data.</returns>
	public virtual object PreviewValueTyped => null;

	/// <summary>Gets the default value object based on the field type.</summary>
	/// <returns>An object that represents the default value object.</returns>
	public virtual object DefaultValueTyped
	{
		get
		{
			if (!m_defaultValueTypedSet || m_Fields.IsDirty)
			{
				if (DefaultValue != null)
				{
					m_defaultValueTyped = DefaultValue;
				}
				else if (!HasExternalDataSource)
				{
					XmlNode nodeInFieldSchema = GetNodeInFieldSchema("DefaultFormula");
					if (nodeInFieldSchema != null)
					{
						SPWeb sPWeb = Web;
						if (sPWeb == null && ParentList != null)
						{
							sPWeb = ParentList.ParentWeb;
						}
						if (sPWeb == null)
						{
							HttpContext current = HttpContext.Current;
							if (current != null)
							{
								sPWeb = SPControl.GetContextWeb(current);
							}
						}
						if (sPWeb != null)
						{
							string bstrString = SPGlobal.HtmlDecode(nodeInFieldSchema.InnerText);
							m_defaultValueTyped = sPWeb.Request.CallCalcEngine(3, sPWeb.Url, null, bstrString, TypeAsString);
						}
					}
				}
				m_defaultValueTypedSet = true;
			}
			return m_defaultValueTyped;
		}
	}

	/// <summary>Gets or sets the default value for a field. </summary>
	/// <returns>A string that contains the default value.</returns>
	[ClientCallable]
	public virtual string DefaultValue
	{
		get
		{
			if (HasExternalDataSource)
			{
				return null;
			}
			XmlNode nodeInFieldSchema = GetNodeInFieldSchema("Default");
			if (nodeInFieldSchema == null)
			{
				return null;
			}
			return SPUtility.GetLocalizedString(nodeInFieldSchema.InnerText, "core", Web.Language);
		}
		[ClientCallableExceptionConstraint(FixedId = "1", ErrorCode = -1, Condition = "The list that the field belongs to has an external data source", ErrorType = typeof(NotSupportedException))]
		set
		{
			if (HasExternalDataSource)
			{
				SPExternalList.ThrowNotSupportedExceptionForProperty("DefaultValue", fInPropertyGetter: false, GetType());
			}
			XmlNode node = Node;
			XmlNode xmlNode = null;
			XmlNode xmlNode2 = null;
			XmlNode xmlNode3 = null;
			for (int i = 0; i < node.ChildNodes.Count; i++)
			{
				switch (node.ChildNodes.Item(i).Name)
				{
				case "DefaultFormula":
					xmlNode2 = node.ChildNodes.Item(i);
					break;
				case "FieldRefs":
					xmlNode3 = node.ChildNodes.Item(i);
					break;
				case "Default":
					xmlNode = node.ChildNodes.Item(i);
					break;
				}
			}
			if (xmlNode2 != null)
			{
				node.RemoveChild(xmlNode2);
			}
			if (xmlNode3 != null)
			{
				node.RemoveChild(xmlNode3);
			}
			if (xmlNode != null)
			{
				xmlNode.InnerText = value;
				return;
			}
			XmlNode xmlNode4 = node.OwnerDocument.CreateElement("Default");
			xmlNode4.InnerText = value;
			node.AppendChild(xmlNode4);
		}
	}

	/// <summary>Gets or sets the default formula for a calculated field. </summary>
	/// <returns>A string that contains the formula.</returns>
	public string DefaultFormula
	{
		get
		{
			if (Fields.List == null && Fields.Web == null)
			{
				throw new SPException(SPResource.GetString("NotAvailOnDetachedField"));
			}
			if (HasExternalDataSource)
			{
				return null;
			}
			XmlNode nodeInFieldSchema = GetNodeInFieldSchema("DefaultFormula");
			if (nodeInFieldSchema == null)
			{
				return null;
			}
			string text = SPGlobal.HtmlDecode(nodeInFieldSchema.InnerText);
			if (text != null)
			{
				SPWeb sPWeb = null;
				string empty = string.Empty;
				if (Fields.List != null)
				{
					sPWeb = Fields.Web;
					empty = Fields.List.InternalName;
					text = sPWeb.Request.CallCalcEngine(5, sPWeb.Url, empty, text, null);
				}
			}
			return text;
		}
		set
		{
			if (Fields.ReadOnly)
			{
				throw new SPException(SPResource.GetString("NotAvailOnDetachedField"));
			}
			if (string.IsNullOrEmpty(value))
			{
				return;
			}
			if (HasExternalDataSource)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("DefaultFormula", value, GetType());
			}
			string text = value;
			text = text.Trim();
			if (text.Substring(0, 1) != "=")
			{
				text = "=" + text;
			}
			XmlNode node = Node;
			int num = -1;
			int num2 = -1;
			int num3 = -1;
			for (int i = 0; i < node.ChildNodes.Count; i++)
			{
				string name = node.ChildNodes.Item(i).Name;
				if (name == "DefaultFormula")
				{
					num2 = i;
				}
				if (name == "FieldRefs")
				{
					num3 = i;
				}
				if (name == "Default")
				{
					num = i;
				}
			}
			if (num >= 0)
			{
				node.RemoveChild(node.ChildNodes.Item(num));
			}
			if (num3 >= 0)
			{
				node.RemoveChild(node.ChildNodes.Item(num3));
			}
			if (num2 >= 0)
			{
				node.ChildNodes.Item(num2).InnerText = text;
				return;
			}
			XmlNode xmlNode = node.OwnerDocument.CreateElement("DefaultFormula");
			xmlNode.InnerText = text;
			node.AppendChild(xmlNode);
		}
	}

	[ClientCallable]
	public string ValidationFormula
	{
		get
		{
			SPFieldCollection fields = Fields;
			SPWeb web = fields.Web;
			SPList list = fields.List;
			if (list == null && web == null)
			{
				SPUtility.ThrowSPExceptionWithTraceTag(859059820u, ULSCat.msoulscat_WSS_General, "NotAvailOnDetachedField");
			}
			XmlNode xmlNode = null;
			if (!HasExternalDataSource)
			{
				xmlNode = GetNodeInFieldSchema("Validation");
			}
			if (xmlNode == null)
			{
				return null;
			}
			string text = SPGlobal.HtmlDecode(xmlNode.InnerText);
			if (!string.IsNullOrEmpty(text) && list != null)
			{
				text = web.Request.CallCalcEngine(4, web.Url, list.InternalName, text, null);
			}
			return text;
		}
		set
		{
			if (Fields.ReadOnly)
			{
				SPUtility.ThrowSPExceptionWithTraceTag(859059821u, ULSCat.msoulscat_WSS_General, "NotAvailOnDetachedField");
			}
			if (!CanValidate)
			{
				SPUtility.ThrowSPExceptionWithTraceTag(859059822u, ULSCat.msoulscat_WSS_General, "ValidationUnsupportedFieldType");
			}
			value = ((!string.IsNullOrEmpty(value)) ? value.Trim() : string.Empty);
			if (value.Length > 0 && value[0] != '=')
			{
				value = "=" + value;
			}
			if ((long)value.Length > 1024L)
			{
				object[] resourceArgs = new object[1] { 1024L };
				SPUtility.ThrowArgumentExceptionWithTraceTag(859059823u, ULSCat.msoulscat_WSS_General, "value", typeof(ArgumentException), "ValidationFormulaLengthExceeded", resourceArgs);
			}
			XmlNode xmlNode = GetNodeInFieldSchema("Validation");
			if (value.Length > 0)
			{
				if (xmlNode == null)
				{
					XmlNode node = Node;
					XmlDocument ownerDocument = node.OwnerDocument;
					xmlNode = ownerDocument.CreateElement("Validation");
					node.AppendChild(xmlNode);
				}
				else
				{
					xmlNode.Attributes.RemoveNamedItem("Script");
				}
				xmlNode.InnerText = value;
			}
			else if (xmlNode != null)
			{
				string namedStringItem = SPGlobal.GetNamedStringItem(xmlNode, "Message");
				if (namedStringItem == null)
				{
					Node.RemoveChild(xmlNode);
					return;
				}
				xmlNode.InnerText = null;
				xmlNode.Attributes.RemoveNamedItem("Script");
			}
		}
	}

	[ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.MaxLength, Value = 1024L)]
	[ClientCallable]
	public string ValidationMessage
	{
		get
		{
			if (Fields.List == null && Fields.Web == null)
			{
				SPUtility.ThrowSPExceptionWithTraceTag(859059826u, ULSCat.msoulscat_WSS_General, "NotAvailOnDetachedField");
			}
			XmlNode xmlNode = null;
			if (!HasExternalDataSource)
			{
				xmlNode = GetNodeInFieldSchema("Validation");
			}
			if (xmlNode == null)
			{
				return null;
			}
			return SPGlobal.GetNamedStringItem(xmlNode, "Message");
		}
		set
		{
			if (Fields.ReadOnly)
			{
				SPUtility.ThrowSPExceptionWithTraceTag(859059831u, ULSCat.msoulscat_WSS_General, "NotAvailOnDetachedField");
			}
			if (!CanValidate)
			{
				SPUtility.ThrowSPExceptionWithTraceTag(859059833u, ULSCat.msoulscat_WSS_General, "ValidationUnsupportedFieldType");
			}
			value = ((!string.IsNullOrEmpty(value)) ? value.Trim() : string.Empty);
			if ((long)value.Length > 1024L)
			{
				object[] resourceArgs = new object[1] { 1024L };
				SPUtility.ThrowArgumentExceptionWithTraceTag(859059834u, ULSCat.msoulscat_WSS_General, "value", typeof(ArgumentException), "ValidationMessageLengthExceeded", resourceArgs);
			}
			XmlNode xmlNode = GetNodeInFieldSchema("Validation");
			if (value.Length > 0)
			{
				if (xmlNode == null)
				{
					XmlNode node = Node;
					XmlDocument ownerDocument = node.OwnerDocument;
					xmlNode = ownerDocument.CreateElement("Validation");
					node.AppendChild(xmlNode);
				}
				SPGlobal.SetNamedStringItem(xmlNode.OwnerDocument, xmlNode, "Message", value);
			}
			else if (xmlNode != null)
			{
				if (string.IsNullOrEmpty(xmlNode.InnerText))
				{
					Node.RemoveChild(xmlNode);
				}
				else
				{
					xmlNode.Attributes.RemoveNamedItem("Message");
				}
			}
		}
	}

	public string ValidationEcmaScript
	{
		get
		{
			string text = null;
			XmlNode nodeInFieldSchema = GetNodeInFieldSchema("Validation");
			if (nodeInFieldSchema != null)
			{
				text = SPGlobal.GetNamedStringItem(nodeInFieldSchema, "Script");
			}
			if (string.IsNullOrEmpty(text))
			{
				text = "function(x){return 1}";
			}
			return text;
		}
	}

	internal string ColName => GetFieldAttributeValue("ColName");

	internal int RowOrdinal
	{
		get
		{
			int outInt = 0;
			GetFieldIntValue("RowOrdinal", out outInt);
			if (outInt >= 0)
			{
				return outInt;
			}
			return 0;
		}
	}

	internal string Customization
	{
		get
		{
			if (m_customizationIsSet)
			{
				return m_customization;
			}
			if (m_customizationIsDirty)
			{
				m_customization = CustomProperties.Xml;
				m_customizationIsDirty = false;
			}
			else
			{
				XmlNode node = Node;
				if (node == null)
				{
					return m_customization;
				}
				for (int i = 0; i < node.ChildNodes.Count; i++)
				{
					string name = node.ChildNodes.Item(i).Name;
					if (name == "Customization")
					{
						m_customization = node.ChildNodes.Item(i).InnerXml;
						break;
					}
				}
			}
			m_customizationIsSet = true;
			return m_customization;
		}
		set
		{
			m_customization = value;
			XmlNode node = Node;
			for (int i = 0; i < node.ChildNodes.Count; i++)
			{
				string name = node.ChildNodes.Item(i).Name;
				if (name == "Customization")
				{
					node.RemoveChild(node.ChildNodes.Item(i));
					break;
				}
			}
			if (!string.IsNullOrEmpty(value))
			{
				XmlNode xmlNode = node.OwnerDocument.CreateElement("Customization");
				xmlNode.InnerXml = value;
				node.AppendChild(xmlNode);
			}
			m_customizationIsSet = true;
			m_customizationIsDirty = false;
			m_customProperties = null;
		}
	}

	private SPSimpleItem CustomProperties
	{
		get
		{
			if (m_customProperties == null)
			{
				SPFieldTypeDefinitionCollection fieldTypeDefinitionCollectionInternal = Fields.Web.FieldTypeDefinitionCollectionInternal;
				string propertySchema = fieldTypeDefinitionCollectionInternal[TypeAsString].PropertySchema;
				if (!string.IsNullOrEmpty(propertySchema))
				{
					SPFieldCollection fieldCollection = new SPFieldCollection(Fields.Web, propertySchema);
					m_customProperties = new SPSimpleItem(fieldCollection, Customization);
				}
			}
			return m_customProperties;
		}
	}

	/// <summary>Gets or sets the type of the field. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPFieldType" /> value that specifies the type of field.</returns>
	[ClientCallable(Name = "FieldTypeKind")]
	public SPFieldType Type
	{
		get
		{
			if (!m_type.HasValue)
			{
				m_type = GetFieldType(TypeAsString);
			}
			return m_type.Value;
		}
		[ClientCallableExceptionConstraint(FixedId = "SPField_Exception_FieldTypeKind_Setter_HasExternalDataSource", ErrorType = typeof(NotSupportedException), Condition = "If this field belongs to a list that has an external data source and FieldTypeKind is changed.")]
		set
		{
			if (HasExternalDataSource)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("Type", value, GetType());
			}
			SetFieldAttributeValue("Type", Enum.GetName(SPFieldType.Invalid.GetType(), value));
			m_type = GetFieldType(TypeAsString);
		}
	}

	/// <summary>Gets the type of the field as a string value. </summary>
	/// <returns>A string that represents the field type.</returns>
	[ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotEmpty)]
	[ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string TypeAsString
	{
		get
		{
			string text = null;
			if (HasExternalDataSource)
			{
				return m_strTypeNameExternalData;
			}
			return GetFieldAttributeValue("Type", 2);
		}
		[ClientCallableExceptionConstraint(FixedId = "1", Condition = "If the list has an external data source", ErrorType = typeof(NotSupportedException))]
		set
		{
			if (HasExternalDataSource)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("TypeAsString", value, GetType());
			}
			SetFieldAttributeValue("Type", value);
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the field is displayed in the form for displaying list items.</summary>
	/// <returns>true to specify that the field is displayed in the form that is used to display list items; otherwise, false.</returns>
	public bool? ShowInDisplayForm
	{
		get
		{
			if (HasExternalDataSource)
			{
				return SPExternalList.ShowFieldInDisplayForm(this);
			}
			string fieldAttributeValue = GetFieldAttributeValue("ShowInDisplayForm", 11);
			if (fieldAttributeValue == "TRUE")
			{
				return true;
			}
			if (fieldAttributeValue == "FALSE")
			{
				return false;
			}
			return null;
		}
		set
		{
			if (HasExternalDataSource && value.HasValue)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("ShowInDisplayForm", value.Value, GetType());
			}
			if (!value.HasValue)
			{
				Node.Attributes.RemoveNamedItem("ShowInDisplayForm");
			}
			else if (value.Value)
			{
				SetFieldAttributeValue("ShowInDisplayForm", "TRUE");
			}
			else
			{
				SetFieldAttributeValue("ShowInDisplayForm", "FALSE");
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the field is displayed in the form that is used to edit list items.</summary>
	/// <returns>true to specify that the field is displayed in the form that is used to edit list items; otherwise, false.</returns>
	public bool? ShowInEditForm
	{
		get
		{
			if (HasExternalDataSource)
			{
				return SPExternalList.ShowFieldInEditForm(this);
			}
			string fieldAttributeValue = GetFieldAttributeValue("ShowInEditForm", 13);
			if (fieldAttributeValue == "TRUE")
			{
				return true;
			}
			if (fieldAttributeValue == "FALSE")
			{
				return false;
			}
			return null;
		}
		set
		{
			if (HasExternalDataSource && value.HasValue)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("ShowInEditForm", value.Value, GetType());
			}
			if (!value.HasValue)
			{
				Node.Attributes.RemoveNamedItem("ShowInEditForm");
			}
			else if (value.Value)
			{
				SetFieldAttributeValue("ShowInEditForm", "TRUE");
			}
			else
			{
				SetFieldAttributeValue("ShowInEditForm", "FALSE");
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the field is displayed in the page for customizing list settings.</summary>
	/// <returns>true to specify that the field is displayed in the page for customizing list settings; otherwise, false.</returns>
	public bool? ShowInListSettings
	{
		get
		{
			if (HasExternalDataSource)
			{
				return SPExternalList.ShowFieldInListSettings(this);
			}
			string fieldAttributeValue = GetFieldAttributeValue("ShowInListSettings", 17);
			if (fieldAttributeValue == "TRUE")
			{
				return true;
			}
			if (fieldAttributeValue == "FALSE")
			{
				return false;
			}
			return null;
		}
		set
		{
			if (HasExternalDataSource && value.HasValue)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("ShowInListSettings", value.Value, GetType());
			}
			if (!value.HasValue)
			{
				Node.Attributes.RemoveNamedItem("ShowInListSettings");
			}
			else if (value.Value)
			{
				SetFieldAttributeValue("ShowInListSettings", "TRUE");
			}
			else
			{
				SetFieldAttributeValue("ShowInListSettings", "FALSE");
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the field is displayed in the form that is used to create list items.</summary>
	/// <returns>true to specify that the field is displayed in the form that is used to create list items; otherwise, false.</returns>
	public bool? ShowInNewForm
	{
		get
		{
			if (HasExternalDataSource)
			{
				return SPExternalList.ShowFieldInNewForm(this);
			}
			string fieldAttributeValue = GetFieldAttributeValue("ShowInNewForm", 12);
			if (fieldAttributeValue == "TRUE")
			{
				return true;
			}
			if (fieldAttributeValue == "FALSE")
			{
				return false;
			}
			return null;
		}
		set
		{
			if (HasExternalDataSource && value.HasValue)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("ShowInNewForm", value.Value, GetType());
			}
			if (!value.HasValue)
			{
				Node.Attributes.RemoveNamedItem("ShowInNewForm");
			}
			else if (value.Value)
			{
				SetFieldAttributeValue("ShowInNewForm", "TRUE");
			}
			else
			{
				SetFieldAttributeValue("ShowInNewForm", "FALSE");
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the field is displayed in pages that are used to view list data.</summary>
	/// <returns>true to specify that the field is displayed in pages that are used to view list data; otherwise, false.</returns>
	public bool? ShowInViewForms
	{
		get
		{
			if (HasExternalDataSource)
			{
				return null;
			}
			return GetFieldAttributeTriValue("ShowInViewForms", 19);
		}
		set
		{
			if (HasExternalDataSource && value.HasValue)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("ShowInViewForms", value.Value, GetType());
			}
			SetFieldAttributeTriValue("ShowInViewForms", value);
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the field derives from a base field type. </summary>
	/// <returns>true if the field derives from a base field type; otherwise, false.</returns>
	[ClientCallable]
	public bool FromBaseType
	{
		get
		{
			if (HasExternalDataSource)
			{
				return false;
			}
			return GetFieldBoolValue("FromBaseType");
		}
	}

	/// <summary>Gets a Boolean value that indicates whether other fields can be derived from the field. </summary>
	/// <returns>true if other fields can be derived from the field; otherwise, false.</returns>
	[ClientCallableProperty(SetProperty = false)]
	public bool Sealed
	{
		get
		{
			if (HasExternalDataSource)
			{
				return true;
			}
			return GetFieldBoolValue("Sealed");
		}
		set
		{
			CheckManageFieldPermissions();
			if (SPBuiltInFieldId.Contains(Id))
			{
				throw new InvalidOperationException();
			}
			if (HasExternalDataSource && !value)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("Sealed", value, GetType());
			}
			SetFieldBoolValue("Sealed", value);
			UpdateCore(bToggleSealed: true);
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the field can be deleted.</summary>
	/// <returns>true if the field can be deleted; otherwise, false.</returns>
	[ClientCallable]
	public bool CanBeDeleted
	{
		get
		{
			if (AllowDeletion.HasValue)
			{
				return AllowDeletion.Value;
			}
			if (!FromBaseType)
			{
				return !Sealed;
			}
			return false;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the field can be deleted.</summary>
	/// <returns>true to specify that the field can be deleted; otherwise, false.</returns>
	public bool? AllowDeletion
	{
		get
		{
			if (HasExternalDataSource)
			{
				return false;
			}
			string fieldAttributeValue = GetFieldAttributeValue("AllowDeletion", 18);
			if (fieldAttributeValue == "TRUE")
			{
				return true;
			}
			if (fieldAttributeValue == "FALSE")
			{
				return false;
			}
			return null;
		}
		set
		{
			CheckManageFieldPermissions();
			if (HasExternalDataSource && value.HasValue)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("AllowDeletion", value.Value, GetType());
			}
			if (!value.HasValue)
			{
				Node.Attributes.RemoveNamedItem("AllowDeletion");
			}
			else if (value.Value)
			{
				SetFieldAttributeValue("AllowDeletion", "TRUE");
			}
			else
			{
				SetFieldAttributeValue("AllowDeletion", "FALSE");
			}
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the column can be hidden through the user interface. </summary>
	/// <returns>true if the column can be hidden; otherwise, false .</returns>
	public bool CanToggleHidden
	{
		get
		{
			if (HasExternalDataSource)
			{
				return false;
			}
			XmlAttributeCollection attributes = Node.Attributes;
			XmlNode namedItem = attributes.GetNamedItem("CanToggleHidden");
			if (namedItem != null)
			{
				if (namedItem.Value == "TRUE" || namedItem.Value == "-1")
				{
					return true;
				}
				return false;
			}
			return attributes.GetNamedItem("Hidden") == null;
		}
	}

	/// <summary>Gets or sets the display size for the field. </summary>
	/// <returns>A string that contains the display size.</returns>
	public string DisplaySize
	{
		get
		{
			if (HasExternalDataSource)
			{
				return null;
			}
			return GetFieldAttributeValue("DisplaySize", 6);
		}
		set
		{
			if (HasExternalDataSource && !string.IsNullOrEmpty(value))
			{
				SPExternalList.ThrowNotSupportedValueForSetter("DisplaySize", value, GetType());
			}
			SetFieldAttributeValue("DisplaySize", value);
		}
	}

	/// <summary>Gets or sets a Boolean value that determines whether the field requires values. </summary>
	/// <returns>true if the field requires values; otherwise, false.</returns>
	[ClientCallable]
	public bool Required
	{
		get
		{
			if (HasExternalDataSource)
			{
				return SPExternalList.IsFieldRequired(this);
			}
			return GetFieldBoolValue("Required", 7);
		}
		[ClientCallableExceptionConstraint(FixedId = "SPField_Exception_Required_HasExternalDataSource", ErrorType = typeof(NotSupportedException), Condition = "If this field belongs to a list that has an external data source and Required is set to true.")]
		set
		{
			if (HasExternalDataSource && value)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("Required", value, GetType());
			}
			SetFieldBoolValue("Required", value);
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether values in the field can be modified. </summary>
	/// <returns>true to specify that the field cannot be modified; otherwise, false.</returns>
	[ClientCallable]
	public bool ReadOnlyField
	{
		get
		{
			if (m_bReadOnlyField.HasValue)
			{
				return m_bReadOnlyField.Value;
			}
			if (HasExternalDataSource)
			{
				m_bReadOnlyField = SPExternalList.IsFieldReadOnly(this);
			}
			else
			{
				m_bReadOnlyField = GetFieldBoolValue("ReadOnly", 5);
			}
			return m_bReadOnlyField.Value;
		}
		[ClientCallableExceptionConstraint(FixedId = "1", Condition = "Thrown when attempting to change the value of ReadOnlyField when this field has an external data source.", ErrorType = typeof(NotSupportedException))]
		set
		{
			if (HasExternalDataSource && value != ReadOnlyField)
			{
				string text = SPResource.GetString(CultureInfo.CurrentUICulture, "ExternalDataLists_ReadOnlyFieldSetterValueNotSupported", value, Title, ParentList.RootFolderUrl);
				ULS.SendTraceTag(1667789367u, ULSCat.msoulscat_WSS_Fields, ULSTraceLevel.High, text);
				throw new NotSupportedException(text);
			}
			m_bReadOnlyField = value;
			SetFieldBoolValue("ReadOnly", value);
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the field is displayed in the list. </summary>
	/// <returns>true if the field is hidden; otherwise, false.</returns>
	[ClientCallable]
	public bool Hidden
	{
		get
		{
			bool flag = false;
			if (HasExternalDataSource)
			{
				return SPExternalList.IsFieldHidden(this);
			}
			return GetFieldBoolValue("Hidden", 4);
		}
		set
		{
			if (!CanToggleHidden)
			{
				throw new SPException(SPResource.GetString("HiddenAttributeUpdateNotAllowed"));
			}
			SetFieldBoolValue("Hidden", value);
			SetFieldBoolValue("CanToggleHidden", attrValue: true);
		}
	}

	/// <summary>Gets or sets the direction of the reading order for the field. </summary>
	/// <returns>A string that contains LTR if the reading order is left-to-right, RTL if it is right-to-left, or none.</returns>
	[ClientCallable]
	public string Direction
	{
		get
		{
			string result = "none";
			object obj = null;
			if (!HasExternalDataSource)
			{
				obj = GetFieldAttributeValue("Direction", 26);
			}
			if (obj != null)
			{
				result = (string)obj;
			}
			return result;
		}
		[ClientCallableExceptionConstraint(FixedId = "1", ErrorCode = -1, Condition = "The list that the field belongs to has an external data source and direction is not equal to none.", ErrorType = typeof(NotSupportedException))]
		set
		{
			if (HasExternalDataSource && value != "none")
			{
				SPExternalList.ThrowNotSupportedValueForSetter("Direction", value, GetType());
			}
			SetFieldAttributeValue("Direction", value);
		}
	}

	/// <summary>Gets the name of a field that represents the next question to which users are taken in a survey, which is dependent on the answer they give to the current question.</summary>
	/// <returns>A string that contains the name of the field to which users are taken.</returns>
	public string JumpToField
	{
		get
		{
			if (HasExternalDataSource)
			{
				return null;
			}
			return GetFieldAttributeValue("JumpTo");
		}
		set
		{
			if (HasExternalDataSource && value != null)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("JumpToField", value, GetType());
			}
			if (!string.IsNullOrEmpty(value))
			{
				SetFieldAttributeValue("JumpTo", value);
			}
			else
			{
				RemoveFieldAttributeValue("JumpTo");
			}
		}
	}

	/// <summary>Gets or sets the Input Method Editor (IME) mode bias to use for the field. The IME enables conversion of keystrokes between languages when one writing system has more characters than can be encoded for the given keyboard. </summary>
	/// <returns>A string that specifies the mode.</returns>
	public virtual string IMEMode
	{
		get
		{
			SPWeb web = Fields.Web;
			if (web == null)
			{
				throw new SPException(SPResource.GetString("NotAvailOnDetachedField"));
			}
			uint lCID = (uint)web.Locale.LCID;
			if (lCID != 1028 && lCID != 2052 && lCID != 3076 && lCID != 4100 && lCID != 1041 && lCID != 1042)
			{
				return null;
			}
			if (HasExternalDataSource)
			{
				return null;
			}
			return GetFieldAttributeValue("IMEMode");
		}
		set
		{
			if (HasExternalDataSource && value != IMEMode)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("IMEMode", value, GetType());
			}
			if (Fields.ReadOnly)
			{
				throw new SPException(SPResource.GetString("NotAvailOnDetachedField"));
			}
			SetFieldAttributeValue("IMEMode", value);
		}
	}

	internal virtual bool ShowInVersionHistoryDefault
	{
		get
		{
			if (!Hidden)
			{
				return !ReadOnlyField;
			}
			return false;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the field is displayed in the page for viewing list item versions.</summary>
	/// <returns>true to specify that the field is displayed in the page for viewing list item versions; otherwise, false.</returns>
	public bool ShowInVersionHistory
	{
		get
		{
			if (HasExternalDataSource)
			{
				return false;
			}
			string fieldAttributeValue = GetFieldAttributeValue("ShowInVersionHistory");
			if (string.IsNullOrEmpty(fieldAttributeValue))
			{
				return ShowInVersionHistoryDefault;
			}
			return GetFieldBoolValue("ShowInVersionHistory");
		}
		set
		{
			if (HasExternalDataSource && value)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("ShowInVersionHistory", value, GetType());
			}
			SetFieldBoolValue("ShowInVersionHistory", value);
		}
	}

	internal bool CAMLRendering
	{
		get
		{
			if (HasExternalDataSource)
			{
				return false;
			}
			string fieldAttributeValueFromSA = GetFieldAttributeValueFromSA("CAMLRendering", 34);
			if (fieldAttributeValueFromSA != null && fieldAttributeValueFromSA == "TRUE")
			{
				return true;
			}
			return false;
		}
	}

	internal bool ServerRender
	{
		get
		{
			if (HasExternalDataSource)
			{
				return false;
			}
			string fieldAttributeValueFromSA = GetFieldAttributeValueFromSA("ServerRender", 38);
			if (fieldAttributeValueFromSA != null && fieldAttributeValueFromSA == "TRUE")
			{
				return true;
			}
			return false;
		}
	}

	/// <summary>Gets a Boolean value that determines whether the field can be sorted. </summary>
	/// <returns>true if the field can be sorted; otherwise, false.</returns>
	[ClientCallable]
	public virtual bool Sortable
	{
		get
		{
			bool flag = false;
			if (HasExternalDataSource)
			{
				if (InternalName.StartsWith("bdil", StringComparison.Ordinal))
				{
					return false;
				}
				return true;
			}
			if (this is SPFieldLookup { AllowMultipleValues: not false })
			{
				return false;
			}
			return GetFieldAttributeValue("Sortable", 20) != "FALSE";
		}
	}

	internal string ClassInfo
	{
		get
		{
			string result = null;
			if (!HasExternalDataSource)
			{
				result = GetFieldAttributeValue("ClassInfo", 21);
			}
			return result;
		}
	}

	public bool ListItemMenu
	{
		get
		{
			if (!fListItemMenu.HasValue)
			{
				if (HasExternalDataSource)
				{
					fListItemMenu = false;
				}
				else if (ListItemMenuAllowed != ListItemMenuState.Allowed)
				{
					if (ListItemMenuAllowed == ListItemMenuState.Required)
					{
						fListItemMenu = true;
					}
					else
					{
						fListItemMenu = false;
					}
				}
				else if (GetFieldAttributeValue("ListItemMenu", 28) == "TRUE")
				{
					fListItemMenu = true;
				}
				else
				{
					fListItemMenu = GUIDHasListItemMenu(Id);
				}
			}
			return fListItemMenu.Value;
		}
		set
		{
			if (ListItemMenuAllowed == ListItemMenuState.Allowed)
			{
				if (HasExternalDataSource)
				{
					SetFieldAttributeValue("ListItemMenu", value ? "TRUE" : "FALSE");
				}
				fListItemMenu = value;
			}
		}
	}

	public ListItemMenuState ListItemMenuAllowed
	{
		get
		{
			if (!HasExternalDataSource)
			{
				switch (GetFieldAttributeValue("ListItemMenuAllowed", 30))
				{
				case "Prohibited":
					fListItemMenuAllowed = ListItemMenuState.Prohibited;
					break;
				case "Required":
					fListItemMenuAllowed = ListItemMenuState.Required;
					break;
				default:
					fListItemMenuAllowed = ListItemMenuState.Allowed;
					break;
				}
			}
			return fListItemMenuAllowed;
		}
		set
		{
			if (!HasExternalDataSource)
			{
				switch (value)
				{
				case ListItemMenuState.Prohibited:
					SetFieldAttributeValue("ListItemMenuAllowed", "Prohibited");
					break;
				case ListItemMenuState.Required:
					SetFieldAttributeValue("ListItemMenuAllowed", "Required");
					break;
				default:
					RemoveFieldAttributeValue("ListItemMenuAllowed");
					break;
				}
				fListItemMenuAllowed = value;
			}
		}
	}

	public bool LinkToItem
	{
		get
		{
			if (!fLinkToItem.HasValue)
			{
				if (HasExternalDataSource)
				{
					fLinkToItem = false;
				}
				else if (LinkToItemAllowed != ListItemMenuState.Allowed)
				{
					if (LinkToItemAllowed == ListItemMenuState.Required)
					{
						fLinkToItem = true;
					}
					else
					{
						fLinkToItem = false;
					}
				}
				else
				{
					fLinkToItem = GetFieldAttributeValue("LinkToItem", 29) == "TRUE";
				}
			}
			return fLinkToItem.Value;
		}
		set
		{
			if (fLinkToItemAllowed == ListItemMenuState.Allowed)
			{
				if (HasExternalDataSource)
				{
					SetFieldAttributeValue("LinkToItem", value ? "TRUE" : "FALSE");
				}
				fLinkToItem = value;
			}
		}
	}

	public ListItemMenuState LinkToItemAllowed
	{
		get
		{
			if (!HasExternalDataSource)
			{
				switch (GetFieldAttributeValue("LinkToItemAllowed", 31))
				{
				case "Prohibited":
					fLinkToItemAllowed = ListItemMenuState.Prohibited;
					break;
				case "Required":
					fLinkToItemAllowed = ListItemMenuState.Required;
					break;
				default:
					fLinkToItemAllowed = ListItemMenuState.Allowed;
					break;
				}
			}
			return fLinkToItemAllowed;
		}
		set
		{
			if (!HasExternalDataSource)
			{
				switch (value)
				{
				case ListItemMenuState.Prohibited:
					SetFieldAttributeValue("LinkToItemAllowed", "Prohibited");
					break;
				case ListItemMenuState.Required:
					SetFieldAttributeValue("LinkToItemAllowed", "Required");
					break;
				default:
					RemoveFieldAttributeValue("LinkToItemAllowed");
					break;
				}
				fLinkToItemAllowed = value;
			}
		}
	}

	public bool CalloutMenu
	{
		get
		{
			if (!fCalloutMenu.HasValue)
			{
				if (HasExternalDataSource)
				{
					fCalloutMenu = false;
				}
				else if (CalloutMenuAllowed != ListItemMenuState.Allowed)
				{
					if (CalloutMenuAllowed == ListItemMenuState.Required)
					{
						fCalloutMenu = true;
					}
					else
					{
						fCalloutMenu = false;
					}
				}
				else
				{
					fCalloutMenu = GetFieldAttributeValue("CalloutMenu", 40) == "TRUE";
				}
			}
			return fCalloutMenu.Value;
		}
		set
		{
			if (fCalloutMenuAllowed == ListItemMenuState.Allowed && !HasExternalDataSource)
			{
				SetFieldAttributeValue("CalloutMenu", value ? "TRUE" : "FALSE");
				fCalloutMenu = value;
			}
		}
	}

	public ListItemMenuState CalloutMenuAllowed
	{
		get
		{
			if (!HasExternalDataSource)
			{
				switch (GetFieldAttributeValue("CalloutMenuAllowed", 41))
				{
				case "Prohibited":
					fCalloutMenuAllowed = ListItemMenuState.Prohibited;
					break;
				case "Required":
					fCalloutMenuAllowed = ListItemMenuState.Required;
					break;
				default:
					fCalloutMenuAllowed = ListItemMenuState.Allowed;
					break;
				}
			}
			return fCalloutMenuAllowed;
		}
		set
		{
			if (!HasExternalDataSource)
			{
				switch (value)
				{
				case ListItemMenuState.Prohibited:
					SetFieldAttributeValue("CalloutMenuAllowed", "Prohibited");
					break;
				case ListItemMenuState.Required:
					SetFieldAttributeValue("CalloutMenuAllowed", "Required");
					break;
				default:
					RemoveFieldAttributeValue("CalloutMenuAllowed");
					break;
				}
				fCalloutMenuAllowed = value;
			}
		}
	}

	internal string DisplayNameSrcField => GetFieldAttributeValue("DisplayNameSrcField", 22);

	/// <summary>Gets a Boolean value that indicates whether the field can be filtered. </summary>
	/// <returns>true if the field can be filtered; otherwise, false.</returns>
	[ClientCallable]
	public virtual bool Filterable
	{
		get
		{
			bool flag = false;
			if (HasExternalDataSource)
			{
				return SPExternalList.IsFieldFilterable(this);
			}
			return GetFieldAttributeValue("Filterable", 23) != "FALSE";
		}
	}

	/// <summary>Gets a Boolean value that indicates whether a filter can be created on a field in a view that does not expand recurring events. </summary>
	/// <returns>true if a filter can be created on the field in a view that does not expand recurring events; otherwise, false.</returns>
	public virtual bool FilterableNoRecurrence
	{
		get
		{
			bool flag = false;
			if (HasExternalDataSource)
			{
				return false;
			}
			return GetFieldAttributeValue("FilterableNoRecurrence") == "TRUE";
		}
	}

	/// <summary>Gets a Boolean value that indicates whether values in the field can be reordered. </summary>
	/// <returns>true if values can be reordered; otherwise, false.</returns>
	public bool Reorderable
	{
		get
		{
			bool flag = false;
			if (HasExternalDataSource)
			{
				return false;
			}
			if (XPath != null && !Hidden)
			{
				return true;
			}
			if (InternalName == "ContentType" || Type == SPFieldType.Attachments || Hidden)
			{
				return false;
			}
			if (ReadOnlyField && Type != SPFieldType.Calculated)
			{
				return false;
			}
			return true;
		}
	}

	public bool CanBeDisplayedInEditForm
	{
		get
		{
			if (!Reorderable)
			{
				return false;
			}
			SPFieldType type = Type;
			if (type == SPFieldType.Computed || type == SPFieldType.File || type == SPFieldType.Integer || type == SPFieldType.Recurrence || type == SPFieldType.CrossProjectLink || type == SPFieldType.AllDayEvent || (type == SPFieldType.Lookup && (this as SPFieldLookup).IsDependentLookup))
			{
				return false;
			}
			return true;
		}
	}

	internal bool HasFieldReferences
	{
		get
		{
			bool result = false;
			if (!HasExternalDataSource)
			{
				result = !string.IsNullOrEmpty((string)FieldsSA[43, m_Index]);
			}
			return result;
		}
	}

	internal string[] InternalFieldReferences
	{
		get
		{
			string[] result = null;
			if (!HasExternalDataSource)
			{
				string text = (string)FieldsSA[43, m_Index];
				if (!string.IsNullOrEmpty(text))
				{
					result = text.Split(';');
				}
			}
			return result;
		}
	}

	/// <summary>Gets a string array that contains the internal names of fields that are referenced in a computed field. </summary>
	public string[] FieldReferences
	{
		get
		{
			string[] internalFieldReferences = InternalFieldReferences;
			if (internalFieldReferences != null)
			{
				for (int i = 0; i < internalFieldReferences.Length; i++)
				{
					string text = internalFieldReferences[i];
					if (text.EndsWith("#original", StringComparison.Ordinal))
					{
						internalFieldReferences[i] = text.Substring(0, text.Length - "#original".Length);
					}
				}
			}
			return internalFieldReferences;
		}
	}

	internal IList<Guid> FieldRefIds
	{
		get
		{
			XmlNode nodeInFieldSchema = GetNodeInFieldSchema("FieldRefs");
			if (nodeInFieldSchema == null)
			{
				return null;
			}
			XmlNodeList childNodes = nodeInFieldSchema.ChildNodes;
			if (childNodes == null)
			{
				return null;
			}
			List<Guid> list = new List<Guid>(childNodes.Count);
			for (int i = 0; i < childNodes.Count; i++)
			{
				try
				{
					Guid item = new Guid(SPGlobal.GetNamedStringItem(childNodes[i], "ID"));
					list.Add(item);
				}
				catch (FormatException)
				{
				}
				catch (ArgumentNullException)
				{
				}
			}
			return list;
		}
	}

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public string SchemaXmlWithResourceTokens
	{
		get
		{
			string text = null;
			if (HasExternalDataSource)
			{
				StringBuilder stringBuilder = new StringBuilder(256);
				using (XmlTextWriter xmlTextWriter = new XmlTextWriter(new StringWriter(stringBuilder, CultureInfo.InvariantCulture)))
				{
					SPExternalList.GenerateFieldSchemaXml(this, xmlTextWriter);
					xmlTextWriter.Flush();
				}
				return stringBuilder.ToString();
			}
			if (m_node == null)
			{
				return (string)FieldsSAFullXML[m_Index];
			}
			return Node.OuterXml;
		}
	}

	/// <summary>Gets or sets the schema that defines the field. </summary>
	/// <returns>A Collaborative Application Markup Language (CAML) string that contains the schema.</returns>
	[ClientCallableConstraint(FixedId = "validstr", Type = ClientCallableConstraintType.Custom, Value = "It MUST be an XML document that conforms to the FieldDefinition type as defined in [MS-WSSCAML] document or a string that is null or empty.")]
	[ClientCallable]
	public string SchemaXml
	{
		get
		{
			string text = null;
			if (HasExternalDataSource)
			{
				StringBuilder stringBuilder = new StringBuilder();
				using (XmlTextWriter xtw = new XmlTextWriter(new StringWriter(stringBuilder, CultureInfo.InvariantCulture)))
				{
					SPExternalList.GenerateFieldSchemaXml(this, xtw);
				}
				return stringBuilder.ToString();
			}
			return Fields.Web.Request.LocalizeText(SchemaXmlWithResourceTokens, (uint)Fields.Web.UICulture.LCID, "core", fIsXml: true);
		}
		[ClientCallableExceptionConstraint(FixedId = "1", Condition = "The list that the field belongs to has an external data source and the set value is not an empty or a null string.", ErrorType = typeof(NotSupportedException))]
		set
		{
			try
			{
				if (HasExternalDataSource)
				{
					if (!string.IsNullOrEmpty(value))
					{
						SPExternalList.ThrowNotSupportedValueForSetter("SchemaXml", value, GetType());
					}
					return;
				}
				if (Fields.ReadOnly)
				{
					ULS.SendTraceTag(3441425u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPField::SchemaXml_set() The following field was set to ReadOnly but an attempt to set it was made: {0}", InternalName);
					throw new SPException(SPResource.GetString("NotAvailOnDetachedField"));
				}
				XmlDocument xmlDocument = new XmlDocument();
				using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(value)))
				{
					xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
					xmlDocument.Load(xmlTextReader);
				}
				XmlElement documentElement = xmlDocument.DocumentElement;
				if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SPX_GU29) && !SPWebPartManager.CanUserScript(Web))
				{
					XmlAttribute xmlAttribute = documentElement.Attributes["JSLink"];
					if (xmlAttribute != null)
					{
						documentElement.Attributes.Remove(xmlAttribute);
					}
				}
				if (documentElement.Attributes["ID"] == null)
				{
					XmlAttribute xmlAttribute2 = xmlDocument.CreateAttribute("ID");
					xmlAttribute2.Value = Id.ToString("B");
					documentElement.Attributes.Append(xmlAttribute2);
				}
				else if (PreventFieldIdOverride())
				{
					documentElement.Attributes["ID"].Value = Id.ToString("B");
				}
				XmlAttribute xmlAttribute3 = null;
				if (Sealed)
				{
					xmlAttribute3 = xmlDocument.CreateAttribute("Sealed");
					xmlAttribute3.Value = "TRUE";
					xmlDocument.DocumentElement.Attributes.Append(xmlAttribute3);
				}
				else if (SPBuiltInFieldId.Contains(Id))
				{
					xmlAttribute3 = xmlDocument.CreateAttribute("Sealed");
					xmlAttribute3.Value = "FALSE";
					xmlDocument.DocumentElement.Attributes.Append(xmlAttribute3);
				}
				if (Fields.List == null)
				{
					XmlAttribute xmlAttribute4 = null;
					if (Hidden)
					{
						xmlAttribute4 = xmlDocument.CreateAttribute("Hidden");
						xmlAttribute4.Value = "TRUE";
						xmlDocument.DocumentElement.Attributes.Append(xmlAttribute4);
					}
					if (xmlDocument.DocumentElement.Attributes["Group"] == null && Group.Length > 0 && Group != SPResource.GetString("CustomColumnsGroup"))
					{
						xmlAttribute4 = xmlDocument.CreateAttribute("Group");
						xmlAttribute4.Value = Group;
						xmlDocument.DocumentElement.Attributes.Append(xmlAttribute4);
					}
					if (ReadOnlyField)
					{
						xmlAttribute4 = xmlDocument.CreateAttribute("ReadOnly");
						xmlAttribute4.Value = "TRUE";
						xmlDocument.DocumentElement.Attributes.Append(xmlAttribute4);
					}
				}
				XmlAttribute xmlAttribute5 = documentElement.Attributes["Version"];
				if (xmlAttribute5 == null)
				{
					xmlAttribute5 = xmlDocument.CreateAttribute("Version");
					documentElement.Attributes.Append(xmlAttribute5);
				}
				SetVersion(Version + 1);
				xmlAttribute5.Value = Version.ToString(SPCodeReader.FormatProvider);
				if (Type == SPFieldType.ModStat || Type == SPFieldType.Computed)
				{
					if (documentElement.ChildNodes.Count == 0)
					{
						documentElement.InnerXml = Node.InnerXml;
					}
					if (documentElement.Attributes["ColName"] == null && Node.Attributes["ColName"] != null)
					{
						XmlAttribute xmlAttribute6 = xmlDocument.CreateAttribute("ColName");
						xmlAttribute6.Value = Node.Attributes["ColName"].Value;
						documentElement.Attributes.Append(xmlAttribute6);
					}
					if (Type == SPFieldType.ModStat)
					{
						if (documentElement.Attributes["FromBaseType"] == null)
						{
							XmlAttribute node = xmlDocument.CreateAttribute("FromBaseType");
							documentElement.Attributes.Append(node);
						}
						documentElement.Attributes["FromBaseType"].Value = "TRUE";
					}
				}
				XmlElement xmlElement = Node as XmlElement;
				if (Type == SPFieldType.Lookup && this is SPFieldLookup { IsDependentLookup: not false })
				{
					SPUtility.ValidateXmlForDepLookup(xmlElement, documentElement);
				}
				if (Fields.List != null && xmlElement.Attributes["Name"] != null)
				{
					if (documentElement.Attributes["Name"] == null)
					{
						XmlAttribute node2 = xmlDocument.CreateAttribute("Name");
						documentElement.Attributes.Append(node2);
					}
					documentElement.Attributes["Name"].Value = xmlElement.Attributes["Name"].Value;
				}
				if (documentElement.Attributes["StaticName"] == null && xmlElement.Attributes["StaticName"] != null)
				{
					XmlAttribute node2 = xmlDocument.CreateAttribute("StaticName");
					documentElement.Attributes.Append(node2);
					documentElement.Attributes["StaticName"].Value = xmlElement.Attributes["StaticName"].Value;
				}
				if (documentElement.Attributes["SourceID"] == null && xmlElement.Attributes["SourceID"] != null)
				{
					XmlAttribute node2 = xmlDocument.CreateAttribute("SourceID");
					documentElement.Attributes.Append(node2);
					documentElement.Attributes["SourceID"].Value = xmlElement.Attributes["SourceID"].Value;
				}
				string outerXml = xmlDocument.DocumentElement.OuterXml;
				bool namedBoolItem = SPGlobal.GetNamedBoolItem(xmlDocument.DocumentElement, "RichText");
				if (Fields.List != null)
				{
					SPSecurity.SetListInHttpContext(HttpContext.Current, Fields.List.InternalName);
					SPWeb web = Fields.Web;
					ULS.SendTraceTag(3441426u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPField::SchemaXml_set() About to call to unmanaged layer to set SchemaXML for a field on a list possibly set for field: {0} with value {1}:", InternalName, outerXml);
					web.Request.UpdateField(web.Url, Fields.List.InternalName, outerXml);
					Fields.SetFieldsStateAsDirty();
					ULS.SendTraceTag(3441427u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPField::SchemaXml_set() Call to unmanaged layer returned. Field Schema possibly set for field: {0}", InternalName);
				}
				else
				{
					string text = string.Empty;
					List<Guid> fids = null;
					List<string> fldTitles = null;
					foreach (XmlNode childNode in xmlDocument.DocumentElement.ChildNodes)
					{
						if (childNode.Name == "Formula")
						{
							text = childNode.InnerText;
							fids = new List<Guid>();
							fldTitles = new List<string>();
							ParseFormula(Fields.Web, text, fids, fldTitles);
							break;
						}
					}
					ULS.SendTraceTag(3441428u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPField::SchemaXml_set() Updating field in SPWeb for field: {0} with value {1}:", InternalName, outerXml);
					UpdateSchemaXmlInWeb(outerXml, bToggleSealed: false, namedBoolItem, bRevertCustomization: false, text, fldTitles, fids);
					ULS.SendTraceTag(3441429u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPField::SchemaXml_set() Updating field in SPWeb complete, possibly successful.");
				}
				if (!m_isMigration)
				{
					Fields.SetFieldsStateAsDirty();
				}
				m_node = null;
				OnUpdated();
			}
			catch (Exception ex)
			{
				SPWeb web2 = Web;
				string text2 = ((web2 == null) ? web2.Url : "(unknown)");
				ULS.SendTraceTag(3286543u, ULSCat.msoulscat_WSS_Fields, ULSTraceLevel.Medium, "Exception ({0}) trying to set the SchemaXml of SPField with Id={1}, Name={2}, WebUrl={3}", ex.ToString(), m_Id.ToString(), InternalName ?? "(unknown)", text2);
				throw;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to propagate changes that are made in the field template to lists that implement the field.</summary>
	/// <returns>true to propagate changes to lists that implement the field; otherwise, false.</returns>
	public bool PushChangesToLists
	{
		get
		{
			return m_bPushdown;
		}
		set
		{
			m_bPushdown = value;
		}
	}

	/// <summary>Gets the version of the field.</summary>
	/// <returns>A 32-bit integer that indicates the field version.</returns>
	public int Version
	{
		get
		{
			int outInt = 0;
			if (!HasExternalDataSource)
			{
				GetFieldIntValue("Version", out outInt);
				outInt = ((outInt >= 0) ? outInt : 0);
			}
			return outInt;
		}
	}

	public string TranslationXml
	{
		get
		{
			if (m_strTranslation == null && !HasExternalDataSource)
			{
				if (Fields.List != null)
				{
					m_strTranslation = string.Empty;
				}
				else
				{
					XmlNode xmlNode = Node.SelectSingleNode("Translations");
					if (xmlNode != null)
					{
						m_strTranslation = xmlNode.OuterXml;
					}
					else
					{
						m_strTranslation = string.Empty;
					}
				}
			}
			return m_strTranslation;
		}
		set
		{
			if (HasExternalDataSource)
			{
				if (!string.IsNullOrEmpty(value))
				{
					SPExternalList.ThrowNotSupportedValueForSetter("TranslationXml", value, GetType());
				}
				return;
			}
			if (Fields.List != null)
			{
				throw new SPException(SPResource.GetString("CannotTranslateField"));
			}
			m_strTranslation = value;
			XmlElement xmlElement = Node as XmlElement;
			XmlElement xmlElement2 = xmlElement.SelectSingleNode("Translations") as XmlElement;
			if (m_strTranslation.Length > 0)
			{
				XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(m_strTranslation));
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlTextReader.MoveToContent();
				string innerXml = xmlTextReader.ReadInnerXml();
				xmlTextReader.Close();
				if (xmlElement2 != null)
				{
					xmlElement.InnerXml = innerXml;
					return;
				}
				xmlElement2 = xmlElement.OwnerDocument.CreateElement("Translations");
				xmlElement2.InnerXml = innerXml;
				xmlElement.AppendChild(xmlElement2);
			}
			else if (xmlElement2 != null)
			{
				xmlElement.RemoveChild(xmlElement2);
			}
		}
	}

	/// <summary>Gets the namespace that defines the field or the GUID of the list in which the custom field has been created through the user interface.</summary>
	/// <returns>A string that contains either a namespace path or a list GUID. </returns>
	public string SourceId
	{
		get
		{
			string text = null;
			if (HasExternalDataSource)
			{
				text = "http://schemas.microsoft.com/sharepoint/v3";
			}
			else
			{
				text = GetFieldAttributeValue("SourceID");
				if (text == null || text.Length == 0)
				{
					text = ((Fields.List != null) ? Fields.List.ID.ToString("B") : ((Fields.Web == null) ? string.Empty : Fields.Web.ID.ToString("B")));
				}
			}
			return text;
		}
	}

	/// <summary>Gets or sets the internal name of the field.</summary>
	/// <returns>A string that specifies the internal name of the field.</returns>
	[ClientCallable]
	public string StaticName
	{
		get
		{
			string text = null;
			if (HasExternalDataSource)
			{
				text = InternalName;
			}
			else
			{
				text = GetFieldAttributeValue("StaticName");
				if (string.IsNullOrEmpty(text))
				{
					if (Fields.List == null)
					{
						text = InternalName;
					}
					else
					{
						SPWeb web = Fields.Web;
						SPField sPField = null;
						try
						{
							sPField = web.AvailableFields[Id];
							text = sPField.StaticName;
						}
						catch (ArgumentException)
						{
							text = InternalName;
						}
					}
				}
			}
			return text;
		}
		[ClientCallableExceptionConstraint(FixedId = "SPField_Exception_StaticName_Setter_HasExternalDataSource", ErrorType = typeof(NotSupportedException), Condition = "If this field belongs to a list that has an external data source and StaticName is changed.")]
		set
		{
			if (HasExternalDataSource)
			{
				if (value != InternalName)
				{
					SPExternalList.ThrowNotSupportedValueForSetter("StaticName", value, GetType());
				}
			}
			else
			{
				SetFieldAttributeValue("StaticName", value);
			}
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the field is implemented in any content type that is used in the site collection.</summary>
	/// <returns>true if the field is implemented in any site collection content type; otherwise, false.</returns>
	public bool UsedInWebContentTypes
	{
		get
		{
			bool result = false;
			if (!HasExternalDataSource)
			{
				if (m_cUsage < 0)
				{
					if (Fields != null && Fields.List == null && Fields.Web != null)
					{
						SPWeb web = Fields.Web;
						SPSite site = web.Site;
						SqlSession sqlSession = site.SqlSession;
						using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_IsFieldTemplateUsedInContentTypeTemplate(site.ID, Id);
						sqlSession.ExecuteNonQuery(sPSqlCommand);
						m_cUsage = sPSqlCommand.ReturnValue;
					}
					else
					{
						m_cUsage = 0;
					}
				}
				result = m_cUsage > 0;
			}
			return result;
		}
	}

	/// <summary>Gets the Web site-relative path to the list in which the field collection is used.</summary>
	/// <returns>A string that contains the Web site-relative path to the parent list.</returns>
	[ClientCallable]
	public string Scope => Fields.GetScope(m_Index);

	internal bool HasExternalDataSource => m_Fields.HasExternalDataSource;

	internal IField CorrespondingEntityField
	{
		get
		{
			IField result = null;
			if (HasExternalDataSource && m_Index > 0 && m_Index < m_Fields.m_cfldViableSPFields)
			{
				int index = m_Fields.ViableSPFieldsIndex[m_Index];
				result = m_Fields.EntityFieldCollection[index];
			}
			return result;
		}
	}

	internal AssociationFieldInfo AssociationInfo
	{
		get
		{
			return m_associnfoForBusinessDataOnly;
		}
		set
		{
			m_associnfoForBusinessDataOnly = value;
		}
	}

	internal bool HasJSonRenderer
	{
		get
		{
			if (hasJSonRenderer.HasValue)
			{
				return hasJSonRenderer.Value;
			}
			hasJSonRenderer = RenderFieldValueAsJson(null) != null;
			return hasJSonRenderer.Value;
		}
	}

	[ClientCallable]
	public virtual string JSLink
	{
		get
		{
			if (string.IsNullOrEmpty(m_jsLink) && !HasExternalDataSource)
			{
				m_jsLink = GetFieldAttributeValueFromSA("JSLink", 37);
			}
			return m_jsLink;
		}
		set
		{
			if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SPX_GU29) || SPWebPartManager.CanUserScript(Web))
			{
				SetFieldAttributeValue("JSLink", value);
				return;
			}
			ULS.SendTraceTag(9200710u, ULSCat.msoulscat_WSS_Fields, ULSTraceLevel.Monitorable, "Failed to Set SPfield.JSLink for Field {0} in List{1} at Web {2}", Title, ParentList.Title, ParentList.ParentWeb.Url);
		}
	}

	internal virtual bool HasClientFieldTemplate => !string.IsNullOrEmpty(JSLink);

	internal virtual bool IsMultiValued => false;

	internal bool IsInstalledProperly
	{
		get
		{
			return m_bInstalledProperly;
		}
		set
		{
			m_bInstalledProperly = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPField" /> class based on the specified field collection object and field name.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection.</param>
	/// <param name="fieldName">A string that contains the name of the field.</param>
	public SPField(SPFieldCollection fields, string fieldName)
	{
		m_Fields = fields;
		m_strInterName = fieldName;
		m_Index = m_Fields.GetIndexForInternalName(m_strInterName);
	}

	internal SPField(SPFieldCollection fields, int ifld)
	{
		m_Fields = fields;
		m_Index = ifld;
		InitInternalName();
	}

	internal SPField(SPFieldCollection fields, int ifld, string typeName)
	{
		m_Fields = fields;
		m_Index = ifld;
		InitInternalName();
		m_strTypeNameExternalData = typeName;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPField" /> class based on the specified field collection object, field type, and field name.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection.</param>
	/// <param name="typeName">A string that contains the name of the field type, which can be a string representation of an <see cref="T:Microsoft.SharePoint.SPFieldType" /> value.</param>
	/// <param name="displayName">A string that contains the display name of the field.</param>
	public SPField(SPFieldCollection fields, string typeName, string displayName)
	{
		if (fields == null || string.IsNullOrEmpty(typeName) || string.IsNullOrEmpty(displayName))
		{
			throw new ArgumentNullException();
		}
		m_Fields = fields;
		XmlDocument xmlDocument = new XmlDocument();
		_ = xmlDocument.DocumentElement;
		m_node = xmlDocument.CreateElement("Field");
		OnInitFieldNode();
		if (HasExternalDataSource)
		{
			m_strInterName = displayName;
			m_strTypeNameExternalData = typeName;
			m_Index = m_Fields.GetIndexForInternalName(m_strInterName);
		}
		else
		{
			SetFieldAttributeValue("Type", typeName);
			SetFieldAttributeValue("DisplayName", displayName);
		}
	}

	protected internal virtual void OnInitFieldNode()
	{
	}

	internal static void AddAttributeNode(XmlNode fieldRefNode, string attributeName, string attributeValue)
	{
		if (attributeValue != null && attributeName != null && fieldRefNode != null)
		{
			XmlAttribute xmlAttribute = fieldRefNode.OwnerDocument.CreateAttribute(attributeName);
			xmlAttribute.Value = attributeValue;
			fieldRefNode.Attributes.SetNamedItem(xmlAttribute);
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public virtual void AnnotateField(XmlNode fieldRefNode)
	{
		AddAttributeNode(fieldRefNode, "FieldType", TypeAsString);
		SPField sPField = this;
		string text = (ParentList.HasExternalDataSource ? string.Empty : DisplayNameSrcField);
		if (!string.IsNullOrEmpty(text))
		{
			sPField = ParentList.Fields.GetFieldByInternalName(text, bThrowException: false);
			if (sPField == null)
			{
				sPField = this;
			}
		}
		else
		{
			text = InternalName;
		}
		AddAttributeNode(fieldRefNode, "RealFieldName", text);
		string direction = sPField.Direction;
		if (!string.IsNullOrEmpty(direction) && !string.Equals(direction, "none", StringComparison.OrdinalIgnoreCase))
		{
			AddAttributeNode(fieldRefNode, "Direction", direction);
		}
		AddAttributeNode(fieldRefNode, "Name", InternalName);
		AddAttributeNode(fieldRefNode, "DisplayName", Title);
		AddAttributeNode(fieldRefNode, "ID", Id.ToString());
		if (sPField.ReadOnlyField || sPField.Type == SPFieldType.Attachments)
		{
			AddAttributeNode(fieldRefNode, "ReadOnly", "TRUE");
		}
		if (CAMLRendering)
		{
			AddAttributeNode(fieldRefNode, "CAMLRendering", "TRUE");
		}
		if (sPField.Type == SPFieldType.URL)
		{
			AddAttributeNode(fieldRefNode, "Format", (((SPFieldUrl)sPField).DisplayFormat == SPUrlFieldFormatType.Image) ? "Image" : "Hyperlink");
		}
		if (!Sortable)
		{
			AddAttributeNode(fieldRefNode, XsltListViewWebPart.sortable, "FALSE");
		}
		if (!string.IsNullOrEmpty(ClassInfo))
		{
			AddAttributeNode(fieldRefNode, "ClassInfo", ClassInfo);
		}
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DocLibAccessbility))
		{
			AddAttributeNode(fieldRefNode, "role", TypeAsString);
			AddAttributeNode(fieldRefNode, "ariaLabel", Title);
		}
	}

	internal void SetFieldIndexedValues(bool bIndexed, bool bAutoIndexed)
	{
		if (HasExternalDataSource)
		{
			if (bIndexed)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("Indexed", bIndexed, GetType());
			}
			if (bAutoIndexed)
			{
				SPExternalList.ThrowNotSupportedValueForSetter("AutoIndexed", bAutoIndexed, GetType());
			}
			return;
		}
		SetFieldBoolValue("Indexed", bIndexed);
		if (bIndexed || bIndexed == bAutoIndexed)
		{
			if (bAutoIndexed)
			{
				SetFieldBoolValue("AutoIndexed", bAutoIndexed);
			}
			else
			{
				RemoveFieldAttributeValue("AutoIndexed");
			}
		}
		else
		{
			ULS.SendTraceTag(5908498u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "The following field indexed value combination is invalid: Indexed = [{0}], AutoIndexed = [{1}].", bIndexed.ToString(), bAutoIndexed.ToString());
		}
	}

	private static bool IsIndexableLookup(SPFieldLookup fldLookup)
	{
		if (fldLookup.IsDependentLookup || fldLookup.AllowMultipleValues || fldLookup.CountRelated)
		{
			return false;
		}
		return !fldLookup.IsLookupToGlobalList;
	}

	private InternalIndexableStatus CanIndex(bool bComposite)
	{
		InternalIndexableStatus result = InternalIndexableStatus.NotIndexable;
		if (!Filterable && !FilterableNoRecurrence)
		{
			return result;
		}
		SPFieldType sPFieldType = Type;
		if (sPFieldType == SPFieldType.Invalid)
		{
			try
			{
				sPFieldType = (SPFieldType)Enum.Parse(typeof(SPFieldType), FieldTypeDefinition.BaseRenderingTypeName);
			}
			catch (ArgumentException)
			{
			}
		}
		switch (sPFieldType)
		{
		case SPFieldType.Number:
		case SPFieldType.Currency:
			return InternalIndexableStatus.Indexable;
		case SPFieldType.Guid:
			if (!bComposite || (Id != SPBuiltInFieldId.WorkflowInstanceID && Id != SPBuiltInFieldId.GUID))
			{
				return InternalIndexableStatus.Indexable;
			}
			return InternalIndexableStatus.NotIndexable;
		case SPFieldType.DateTime:
			return InternalIndexableStatus.LimitedIndexable;
		case SPFieldType.Text:
		case SPFieldType.Choice:
			if (!bComposite)
			{
				return InternalIndexableStatus.Indexable;
			}
			return InternalIndexableStatus.NotIndexable;
		case SPFieldType.Boolean:
			if (Id != SPBuiltInFieldId._HasCopyDestinations)
			{
				return InternalIndexableStatus.Indexable;
			}
			return InternalIndexableStatus.NotIndexable;
		case SPFieldType.Integer:
			if (Id != SPBuiltInFieldId._UIVersion)
			{
				return InternalIndexableStatus.Indexable;
			}
			return InternalIndexableStatus.NotIndexable;
		case SPFieldType.Lookup:
		case SPFieldType.User:
			if (this is SPFieldLookup fldLookup && IsIndexableLookup(fldLookup))
			{
				return InternalIndexableStatus.Indexable;
			}
			return InternalIndexableStatus.NotIndexable;
		case SPFieldType.ContentTypeId:
			if (Id == SPBuiltInFieldId.ContentTypeId)
			{
				return InternalIndexableStatus.Indexable;
			}
			return InternalIndexableStatus.NotIndexable;
		default:
			return InternalIndexableStatus.NotIndexable;
		}
	}

	internal void ClearDefaultValueAndDefaultFormula()
	{
		XmlNode node = Node;
		XmlNode xmlNode = null;
		XmlNode xmlNode2 = null;
		XmlNode xmlNode3 = null;
		for (int i = 0; i < node.ChildNodes.Count; i++)
		{
			switch (node.ChildNodes.Item(i).Name)
			{
			case "DefaultFormula":
				xmlNode2 = node.ChildNodes.Item(i);
				break;
			case "FieldRefs":
				xmlNode3 = node.ChildNodes.Item(i);
				break;
			case "Default":
				xmlNode = node.ChildNodes.Item(i);
				break;
			}
		}
		if (xmlNode2 != null)
		{
			node.RemoveChild(xmlNode2);
		}
		if (xmlNode3 != null)
		{
			node.RemoveChild(xmlNode3);
		}
		if (xmlNode != null)
		{
			node.RemoveChild(xmlNode);
		}
	}

	[ClientCallableMethod(Name = "SetShowInDisplayForm")]
	internal void SetShowInDisplayForm(bool value)
	{
		ShowInDisplayForm = value;
		Update();
	}

	[ClientCallableMethod(Name = "SetShowInEditForm")]
	internal void SetShowInEditForm(bool value)
	{
		ShowInEditForm = value;
		Update();
	}

	[ClientCallableMethod(Name = "SetShowInNewForm")]
	internal void SetShowInNewForm(bool value)
	{
		ShowInNewForm = value;
		Update();
	}

	private bool? GetFieldAttributeTriValue(string strAttribute, int icol)
	{
		string fieldAttributeValue = GetFieldAttributeValue(strAttribute, icol);
		if (fieldAttributeValue == "TRUE")
		{
			return true;
		}
		if (fieldAttributeValue == "FALSE")
		{
			return false;
		}
		return null;
	}

	private void SetFieldAttributeTriValue(string strAttribute, bool? value)
	{
		if (!value.HasValue)
		{
			Node.Attributes.RemoveNamedItem(strAttribute);
		}
		else if (value.Value)
		{
			SetFieldAttributeValue(strAttribute, "TRUE");
		}
		else
		{
			SetFieldAttributeValue(strAttribute, "FALSE");
		}
	}

	private void CheckManageFieldPermissions()
	{
		if (m_Fields != null)
		{
			if (ParentList != null)
			{
				ParentList.CheckPermissions(SPBasePermissions.ManageLists);
			}
			else if (!m_Fields.Web.CurrentUser.IsSiteAdmin)
			{
				throw new UnauthorizedAccessException(SPResource.GetString("NeedToBeSiteAdmin"));
			}
		}
	}

	internal void ReplaceFieldChild(SPField fldNew, string tagName)
	{
		XmlNode nodeInFieldSchema = GetNodeInFieldSchema(tagName);
		XmlNode nodeInFieldSchema2 = fldNew.GetNodeInFieldSchema(tagName);
		XmlDocument ownerDocument = Node.OwnerDocument;
		XmlNode xmlNode = null;
		if (nodeInFieldSchema2 != null)
		{
			xmlNode = ownerDocument.ImportNode(nodeInFieldSchema2, deep: true);
		}
		if (xmlNode == null)
		{
			if (nodeInFieldSchema != null)
			{
				Node.RemoveChild(nodeInFieldSchema);
			}
		}
		else if (nodeInFieldSchema != null)
		{
			Node.ReplaceChild(xmlNode, nodeInFieldSchema);
		}
		else
		{
			Node.AppendChild(xmlNode);
		}
	}

	private bool FixFieldRefs()
	{
		XmlNode nodeInFieldSchema = GetNodeInFieldSchema("FieldRefs");
		if (nodeInFieldSchema == null)
		{
			return false;
		}
		if (nodeInFieldSchema.ChildNodes == null)
		{
			return false;
		}
		bool result = false;
		int count = nodeInFieldSchema.ChildNodes.Count;
		for (int num = count - 1; num >= 0; num--)
		{
			XmlNode xmlNode = nodeInFieldSchema.ChildNodes[num];
			string namedStringItem = SPGlobal.GetNamedStringItem(xmlNode, "Name");
			string namedStringItem2 = SPGlobal.GetNamedStringItem(xmlNode, "ID");
			Guid empty = Guid.Empty;
			if (!string.IsNullOrEmpty(namedStringItem2))
			{
				try
				{
					empty = new Guid(namedStringItem2);
					if (Fields.GetFieldById(empty, bThrowException: false) == null)
					{
						nodeInFieldSchema.RemoveChild(xmlNode);
						result = true;
					}
				}
				catch (FormatException)
				{
				}
			}
			else if (!string.IsNullOrEmpty(namedStringItem) && Fields.GetFieldByInternalName(namedStringItem, bThrowException: false) == null)
			{
				nodeInFieldSchema.RemoveChild(xmlNode);
				result = true;
			}
		}
		return result;
	}

	internal void SetSchemaXmlForMigration(string value)
	{
		bool isMigration = m_isMigration;
		m_isMigration = true;
		SchemaXml = value;
		m_isMigration = isMigration;
	}

	internal string GenerateSchemaXmlForExport(bool addOverWriteAttribute, bool removeSealedAttribute)
	{
		string schemaXml = SchemaXml;
		schemaXml = SPUtility.RemoveXmlAttributeWithNameFromFirstNode(schemaXml, "Field", "Version");
		if (removeSealedAttribute)
		{
			schemaXml = SPUtility.RemoveXmlAttributeWithNameFromFirstNode(schemaXml, "Field", "Sealed");
		}
		if (addOverWriteAttribute)
		{
			string attributeNameValue = "Overwrite" + "=\"TRUE\"";
			schemaXml = SPUtility.AddXmlAttributeToFirstNode(schemaXml, "Field", attributeNameValue);
		}
		return schemaXml;
	}

	private static bool PreventFieldIdOverride()
	{
		SPFarm local = SPFarm.Local;
		if (local != null && local.ServerDebugFlags.Contains(1017))
		{
			return false;
		}
		return true;
	}

	public virtual string RenderFieldValueAsJson(object value)
	{
		return null;
	}

	internal string JSonString(string data)
	{
		return "\"" + JsonWriter.EscapeJScriptString(data) + "\"";
	}

	public virtual Dictionary<string, object> GetJsonClientFormFieldSchema(SPControlMode mode)
	{
		if (m_fieldSchema == null)
		{
			m_fieldSchema = new Dictionary<string, object>();
			m_fieldSchema["Id"] = Id;
			m_fieldSchema["Title"] = Title;
			m_fieldSchema["Hidden"] = Hidden;
			m_fieldSchema["IMEMode"] = IMEMode;
			m_fieldSchema["Name"] = InternalName;
			m_fieldSchema["Required"] = Required;
			m_fieldSchema["Direction"] = Direction;
			m_fieldSchema["FieldType"] = TypeAsString;
			m_fieldSchema["Description"] = Description;
			m_fieldSchema["ReadOnlyField"] = ReadOnlyField;
			m_fieldSchema["Type"] = GetTypeOrBaseTypeIfTypeIsInvalid().ToString();
		}
		return m_fieldSchema;
	}

	private void InitInternalName()
	{
		if (HasExternalDataSource)
		{
			if (m_Index == 0)
			{
				m_strInterName = "BdcIdentity";
			}
			else
			{
				m_strInterName = SPExternalList.ComputeSPFieldNameFromBdcFieldName(Web, CorrespondingEntityField.Name);
			}
		}
		else
		{
			m_strInterName = (string)FieldsSA[0, m_Index];
		}
	}

	protected internal virtual bool HasValue(object value)
	{
		if (value == DBNull.Value || value == null)
		{
			return false;
		}
		return true;
	}

	/// <summary>Returns the field value as plain text.</summary>
	/// <returns>A string that contains the value as plain text, for example, without HTML.</returns>
	/// <param name="value">An object that represents the value to convert.</param>
	public virtual string GetFieldValueAsText(object value)
	{
		if (value == null)
		{
			return string.Empty;
		}
		return value.ToString();
	}

	/// <summary>Returns the field value in HTML format in order to render the field value directly on the page.</summary>
	/// <returns>A string that contains the value in HTML format.</returns>
	/// <param name="value">An object that represents the value to convert.</param>
	public virtual string GetFieldValueAsHtml(object value)
	{
		return SPHttpUtility.HtmlEncode(GetFieldValueAsText(value));
	}

	/// <summary>Returns the field value that is rendered in Edit mode in Edit and New forms.</summary>
	/// <returns>A string that contains the field value that is rendered in Edit mode.</returns>
	/// <param name="value">An object that represents the value object to convert.</param>
	public virtual string GetFieldValueForEdit(object value)
	{
		return GetFieldValueAsText(value);
	}

	public virtual object GetFieldValueForClientRender(SPItem item, SPControlMode mode)
	{
		if (item != null)
		{
			switch (mode)
			{
			case SPControlMode.Invalid:
				break;
			case SPControlMode.Display:
				return GetFieldValueAsText(item[InternalName]);
			case SPControlMode.Edit:
				return GetFieldValueForEdit(item[InternalName]);
			default:
				return GetFieldValueForEdit(DefaultValueTyped);
			}
		}
		return string.Empty;
	}

	/// <summary>Used for data serialization logic and for field validation logic that is specific to a custom field type to convert the field value object into a validated, serialized string.</summary>
	/// <returns>A string that serializes the value object.</returns>
	/// <param name="value">An object that represents the value object to convert.</param>
	public virtual string GetValidatedString(object value)
	{
		return value?.ToString();
	}

	/// <summary>Converts the specified value into a field type value object when the field type requires a complex data type that is different from the parent field type.</summary>
	/// <returns>An object that repesents the field type value object.</returns>
	/// <param name="value">A string to convert into a field type value object.</param>
	public virtual object GetFieldValue(string value)
	{
		return value;
	}

	internal virtual void CheckRequiredValue(string value)
	{
		if (string.IsNullOrEmpty(value) && Required)
		{
			throw new SPFieldValidationException(SPResource.GetString("MissingRequiredField"));
		}
	}

	public virtual void ParseAndSetValue(SPListItem item, string value)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		item[InternalName] = ParseValue(item, value);
	}

	public virtual object ParseValue(SPListItem item, string value)
	{
		CheckRequiredValue(value);
		if (string.IsNullOrEmpty(value))
		{
			return null;
		}
		return value;
	}

	[ClientCallable(Name = "ValidateSetValue")]
	public void ValidateParseAndSetValue([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPListItem item, string value)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		item[InternalName] = ValidateAndParseValue(item, value);
	}

	public virtual object ValidateAndParseValue(SPListItem item, string value)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		CheckRequiredValue(value);
		return ParseValue(item, value);
	}

	/// <summary>Returns the value that is contained by the specified property.</summary>
	/// <returns>A string that contains the value of a property.</returns>
	/// <param name="propertyName">A string that contains the name of the property.</param>
	public virtual string GetProperty(string propertyName)
	{
		if (string.IsNullOrEmpty(propertyName))
		{
			throw new ArgumentNullException();
		}
		string result = null;
		switch (propertyName)
		{
		case "Type":
			result = TypeAsString;
			break;
		case "InternalName":
			result = InternalName;
			break;
		case "Title":
			result = Title;
			break;
		case "Description":
			result = Description;
			break;
		case "DefaultFormula":
			result = DefaultFormula;
			break;
		case "DefaultValue":
			result = DefaultValue;
			break;
		default:
			if (!HasExternalDataSource)
			{
				result = GetFieldAttributeValue(propertyName);
			}
			break;
		}
		return result;
	}

	/// <summary>Returns the value of a custom property as an object.</summary>
	/// <returns>An object that represents the property value.</returns>
	/// <param name="propertyName">A string that contains the name of the property.</param>
	public object GetCustomProperty(string propertyName)
	{
		if (string.IsNullOrEmpty(propertyName))
		{
			throw new ArgumentNullException();
		}
		if (CustomProperties == null)
		{
			return null;
		}
		return CustomProperties[propertyName];
	}

	/// <summary>Sets a value for a specified property.</summary>
	/// <param name="propertyName">A string that contains the property name.</param>
	/// <param name="propertyValue">An object that represents the property value.</param>
	public void SetCustomProperty(string propertyName, object propertyValue)
	{
		if (string.IsNullOrEmpty(propertyName))
		{
			throw new ArgumentNullException();
		}
		if (CustomProperties != null)
		{
			CustomProperties[propertyName] = propertyValue;
			m_customizationIsDirty = true;
			m_customizationIsSet = false;
		}
	}

	/// <summary>Occurs after a field is added.</summary>
	/// <param name="op">An <see cref="T:Microsoft.SharePoint.SPAddFieldOptions" /> value that specifies an option that is implemented after the field is created.</param>
	public virtual void OnAdded(SPAddFieldOptions op)
	{
	}

	public virtual void OnAddingToContentType(SPContentType contentType)
	{
	}

	public virtual void OnDeletingFromContentType(SPContentType contentType)
	{
	}

	/// <summary>Occurs after changes are made to a field.</summary>
	public virtual void OnUpdated()
	{
	}

	/// <summary>Occurs when a field is being deleted.</summary>
	public virtual void OnDeleting()
	{
	}

	/// <summary>Returns the title of the field. </summary>
	/// <returns>A string that contains the title.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		return Title;
	}

	/// <summary>Updates the database with changes that are made to the field and optionally propagates the changes to lists that implement the field.</summary>
	/// <param name="pushChangesToLists">true to propagate changes to lists that implement the field; otherwise, false.</param>
	[ClientCallable(Name = "UpdateAndPushChanges", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	[ClientCallableExceptionConstraint(FixedId = "2", ErrorCode = -2130246238, Condition = "Tying to un-index a field which does not allow duplicate values.", ErrorType = typeof(SPException))]
	[ClientCallableExceptionConstraint(FixedId = "3", ErrorCode = -2130246236, Condition = "Trying to change the type of a field which does not allow duplicate values.", ErrorType = typeof(SPException))]
	[ClientCallableExceptionConstraint(FixedId = "6", ErrorCode = -2130246331, Condition = "Trying to change the type of a field which is also changing to be indexed or which is already indexed.", ErrorType = typeof(SPException))]
	public void Update(bool pushChangesToLists)
	{
		bool pushChangesToLists2 = PushChangesToLists;
		PushChangesToLists = pushChangesToLists;
		Update();
		PushChangesToLists = pushChangesToLists2;
	}

	/// <summary>Updates the database with changes that are made to the field.</summary>
	[ClientCallableExceptionConstraint(FixedId = "2", ErrorCode = -2130246238, Condition = "Tying to un-index a field which does not allow duplicate values.", ErrorType = typeof(SPException))]
	[ClientCallableExceptionConstraint(FixedId = "3", ErrorCode = -2130246236, Condition = "Trying to change the type of a field which does not allow duplicate values.", ErrorType = typeof(SPException))]
	[ClientCallableExceptionConstraint(FixedId = "6", ErrorCode = -2130246331, Condition = "Trying to change the type of a field which is also changing to be indexed or which is already indexed.", ErrorType = typeof(SPException))]
	[ClientCallable]
	public virtual void Update()
	{
		if (m_titleResource != null)
		{
			m_titleResource.UpdateInternal();
		}
		if (m_descriptionResource != null)
		{
			m_descriptionResource.UpdateInternal();
		}
		UpdateCore(bToggleSealed: false);
	}

	internal void UpdateCore(bool bToggleSealed)
	{
		try
		{
			if (Fields.ReadOnly)
			{
				throw new SPException(SPResource.GetString("NotAvailOnDetachedField"));
			}
			SetVersion(Version + 1);
			if (!bToggleSealed)
			{
				if (m_customizationIsDirty)
				{
					Customization = CustomProperties.Xml;
				}
				if (Fields.List != null)
				{
					SPSecurity.SetListInHttpContext(HttpContext.Current, Fields.List.InternalName);
					if (InternalName == "ContentType" && Indexed)
					{
						Indexed = false;
						SPField field = Fields.GetField("ContentTypeId");
						if (field != null && !field.Indexed)
						{
							field.Indexed = true;
							field.Update();
						}
					}
					SPWeb web = Fields.Web;
					web.Request.UpdateField(web.Url, Fields.List.InternalName, Node.OuterXml);
				}
				else
				{
					UpdateInWeb(bToggleSealed);
				}
			}
			else if (Fields.List != null)
			{
				SPWeb web2 = Fields.Web;
				web2.Request.SealField(web2.Url, Fields.List.InternalName, Node.OuterXml);
			}
			else
			{
				UpdateInWeb(bToggleSealed);
			}
			Fields.SetFieldsStateAsDirty();
			m_node = null;
			OnUpdated();
		}
		catch (Exception ex)
		{
			SPWeb web3 = Web;
			string text = ((web3 == null) ? web3.Url : "(unknown)");
			ULS.SendTraceTag(3286544u, ULSCat.msoulscat_WSS_Fields, ULSTraceLevel.Medium, "Exception ({0}) trying to Update SPField with Id={1}, Name={2}, WebUrl={3}", ex.ToString(), m_Id.ToString(), InternalName ?? "(unknown)", text);
			throw;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public ICollection<SPFieldTemplateUsage> ListsFieldUsedIn()
	{
		List<SPFieldTemplateUsage> list = new List<SPFieldTemplateUsage>();
		SqlDataReader reader;
		using (GetSqlDataForPushdown(out reader))
		{
			using (reader)
			{
				if (reader != null)
				{
					while (reader.Read())
					{
						SPFieldTemplateUsage sPFieldTemplateUsage = new SPFieldTemplateUsage();
						sPFieldTemplateUsage.WebID = (Guid)reader[0];
						sPFieldTemplateUsage.ListID = (Guid)reader[1];
						list.Add(sPFieldTemplateUsage);
					}
					reader.Close();
				}
			}
		}
		return list;
	}

	/// <summary>Deletes the field.</summary>
	[ClientCallableExceptionConstraint(FixedId = "3", ErrorType = typeof(InvalidOperationException), Condition = "The field cannot be deleted because it does not allow deletion.")]
	[ClientCallableMethod(Name = "DeleteObject", RemoveThisObjectFromParentCollection = true)]
	public void Delete()
	{
		Fields.Delete(InternalName);
	}

	internal static SPFieldType GetFieldType(string strType)
	{
		if (s_dictType == null)
		{
			Hashtable hashtable = new Hashtable();
			Array values = Enum.GetValues(typeof(SPFieldType));
			foreach (SPFieldType item in values)
			{
				hashtable[Enum.GetName(typeof(SPFieldType), item)] = item;
			}
			hashtable["LookupMulti"] = hashtable["Lookup"];
			hashtable["UserMulti"] = hashtable["User"];
			Interlocked.CompareExchange(ref s_dictType, hashtable, null);
		}
		if (s_dictType != null)
		{
			object obj = s_dictType[strType];
			if (obj != null)
			{
				return (SPFieldType)obj;
			}
			return SPFieldType.Invalid;
		}
		ULS.SendTraceTag(2221014u, ULSCat.msoulscat_WSS_Fields, ULSTraceLevel.High, "Cannot find the FieldType", strType);
		return SPFieldType.Invalid;
	}

	internal static string SqlBinaryFromGuid(Guid id)
	{
		byte[] array = id.ToByteArray();
		StringBuilder stringBuilder = new StringBuilder(34);
		stringBuilder.Append("0x");
		foreach (byte b in array)
		{
			stringBuilder.AppendFormat("{0:x2}", b);
		}
		return stringBuilder.ToString();
	}

	internal void SetHidden(bool value)
	{
		SetFieldBoolValue("Hidden", value);
	}

	internal string GetFieldAttributeValueNotNull(string attrName)
	{
		string namedStringItem = SPGlobal.GetNamedStringItem(Node, attrName);
		if (namedStringItem == null)
		{
			return string.Empty;
		}
		return namedStringItem;
	}

	private string GetFieldAttributeValueFromSA(string attrName, int columnNumberInSA)
	{
		if (HasExternalDataSource)
		{
			if (m_node == null)
			{
				return string.Empty;
			}
			return SPGlobal.GetNamedStringItem(Node, attrName);
		}
		return (string)FieldsSA[columnNumberInSA, m_Index];
	}

	internal string GetFieldAttributeValue(string attrName, int columnNumberInSA)
	{
		if (m_node == null)
		{
			if (HasExternalDataSource)
			{
				SPExternalList.ThrowNotSupportedExceptionForMethod("GetFieldAttributeValue", GetType());
			}
			return (string)FieldsSA[columnNumberInSA, m_Index];
		}
		return SPGlobal.GetNamedStringItem(Node, attrName);
	}

	internal string GetFieldAttributeValue(string attrName)
	{
		if (HasExternalDataSource)
		{
			SPExternalList.ThrowNotSupportedExceptionForMethod("GetFieldAttributeValue", GetType());
		}
		return SPGlobal.GetNamedStringItem(Node, attrName);
	}

	internal string SetFieldAttributeValue(string attrName, string attrValue)
	{
		if (Node == null)
		{
			string strMessage = SPResource.GetString("FieldCannotBeUpdated", Title);
			throw new SPException(strMessage);
		}
		return SPGlobal.SetNamedStringItem(Node.OwnerDocument, Node, attrName, attrValue);
	}

	private static bool GUIDHasListItemMenu(Guid FieldId)
	{
		if (!(FieldId == SPBuiltInFieldId.URLwMenu) && !(FieldId == SPBuiltInFieldId.LinkTitle) && !(FieldId == SPBuiltInFieldId.LinkFilename))
		{
			return FieldId == SPBuiltInFieldId.LinkDiscussionTitle;
		}
		return true;
	}

	internal bool RemoveFieldAttributeValue(string attrName)
	{
		return Node.Attributes.RemoveNamedItem(attrName) != null;
	}

	internal static bool GetBoolValueFromString(string val, int LCID)
	{
		if (!string.IsNullOrEmpty(val) && (val.Equals("$Resources:core,True_Unless_Jpn") || val.Equals("$Resources:core,True_Unless_Jpn;")))
		{
			return CultureInfo.CurrentUICulture.LCID != 1041;
		}
		if (!string.IsNullOrEmpty(val) && (string.Equals(val, "TRUE", StringComparison.OrdinalIgnoreCase) || SPUtility.GetLocalizedString(val, "core", (uint)LCID) == "TRUE" || val == "-1" || val == "1"))
		{
			return true;
		}
		return false;
	}

	internal bool GetFieldBoolValue(string attrName, int columnNumberInSA)
	{
		if (m_node == null)
		{
			string val = (string)FieldsSA[columnNumberInSA, m_Index];
			return GetBoolValueFromString(val, Fields.Web.UICulture.LCID);
		}
		return SPGlobal.GetNamedBoolItem(Node, attrName);
	}

	internal bool GetFieldBoolValue(string attrName)
	{
		return SPGlobal.GetNamedBoolItem(Node, attrName);
	}

	internal bool SetFieldBoolValue(string attrName, bool attrValue)
	{
		return SPGlobal.SetNamedBoolItem(Node.OwnerDocument, Node, attrName, attrValue);
	}

	internal bool GetFieldIntValue(string attrName, out int outInt)
	{
		return SPGlobal.GetNamedIntItem(Node, attrName, out outInt);
	}

	internal int SetFieldIntValue(string attrName, int attrValue)
	{
		return SPGlobal.SetNamedIntItem(Node.OwnerDocument, Node, attrName, attrValue);
	}

	internal XmlNode GetNodeFromXmlDom(string nodeName)
	{
		XmlNodeList childNodes = Node.ChildNodes;
		for (int i = 0; i < childNodes.Count; i++)
		{
			if (childNodes.Item(i).Name == nodeName)
			{
				return childNodes.Item(i);
			}
		}
		return null;
	}

	internal string SetInnerXmlForNode(string nodeName, string xml)
	{
		XmlNode xmlNode = GetNodeFromXmlDom(nodeName);
		if (xml != null)
		{
			if (xmlNode == null)
			{
				xmlNode = Node.OwnerDocument.CreateElement(nodeName);
				Node.AppendChild(xmlNode);
			}
			xmlNode.InnerXml = xml;
			return xml;
		}
		xmlNode?.ParentNode.RemoveChild(xmlNode);
		return null;
	}

	internal void SetVersion(int value)
	{
		SetFieldIntValue("Version", value);
	}

	private XmlNode GetNodeInFieldSchema(string nodeName)
	{
		XmlNodeList childNodes = Node.ChildNodes;
		for (int i = 0; i < childNodes.Count; i++)
		{
			XmlNode xmlNode = childNodes.Item(i);
			if (xmlNode.Name == nodeName)
			{
				return xmlNode;
			}
		}
		return null;
	}

	private void UpdateInWeb(bool bToggleSealed)
	{
		if (this is SPFieldCalculated sPFieldCalculated)
		{
			List<Guid> fids = new List<Guid>();
			List<string> fldTitles = new List<string>();
			if (sPFieldCalculated.Formula != null)
			{
				ParseFormula(Fields.Web, sPFieldCalculated.Formula, fids, fldTitles);
			}
			UpdateSchemaXmlInWeb(Node.OuterXml, bToggleSealed, bRichText: false, bRevertCustomization: false, sPFieldCalculated.Formula, fldTitles, fids);
			return;
		}
		string namedStringItem = SPGlobal.GetNamedStringItem(Node, "RelationshipDeleteBehavior");
		if (!string.IsNullOrEmpty(namedStringItem) && string.Compare(namedStringItem, "None", ignoreCase: true, CultureInfo.InvariantCulture) != 0)
		{
			throw new SPException(SPResource.GetString("LookupRelationshipsSiteColumnsCannotHaveRI"));
		}
		string namedStringItem2 = SPGlobal.GetNamedStringItem(Node, "EnforceUniqueValues");
		if (!string.IsNullOrEmpty(namedStringItem2) && string.Compare(namedStringItem2, "true", ignoreCase: true, CultureInfo.InvariantCulture) == 0)
		{
			Guid fieldId = new Guid(SPGlobal.GetNamedStringItem(Node, "ID"));
			if (SPUtility.IsBuiltInFieldDisallowingUniqueness(fieldId))
			{
				throw new SPException(SPResource.GetString("EnforceUniqueValuesDisallowedOnBuiltInFieldId"));
			}
		}
		UpdateSchemaXmlInWeb(Node.OuterXml, bToggleSealed, bRichText: false, bRevertCustomization: false, string.Empty, null, null);
	}

	public void RevertCustomizations()
	{
		if (!SPBuiltInFieldId.Contains(Id))
		{
			throw new SPException(SPResource.GetString("AccessDenied"));
		}
		if (Fields.List != null || Fields.FromContentType)
		{
			throw new SPException(SPResource.GetString("AccessDenied"));
		}
		UpdateSchemaXmlInWeb(null, bToggleSealed: false, bRichText: false, bRevertCustomization: true, string.Empty, null, null);
		Fields.SetFieldsStateAsDirty();
	}

	private void UpdateSchemaXmlInWeb(string strXml, bool bToggleSealed, bool bRichText, bool bRevertCustomization, string strFmla, List<string> fldTitles, List<Guid> fids)
	{
		SPWeb web = Fields.Web;
		web.CheckAccessContentTypesPermission(update: true);
		SPSite site = web.Site;
		using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_UpdateContentTypeInScope(site.ID, 0, web.StoreRelativeUrl, Id.ToByteArray(), (strXml == null) ? string.Empty : strXml, bRevertCustomization ? ((int?)null) : new int?(Version - 1), (m_featureId != Guid.Empty) ? new Guid?(m_featureId) : ((Guid?)null), (m_solutionId != Guid.Empty) ? new Guid?(m_solutionId) : ((Guid?)null), false))
		{
			site.SqlSession.ExecuteNonQuery(sPSqlCommand);
			int returnValue = sPSqlCommand.ReturnValue;
			if (returnValue == 1150)
			{
				SetVersion(Version - 1);
				ULS.SendTraceTag(3441430u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPField::UpdateSchemaXmlInWeb() site.SqlSession.ExecuteNonQuery({0}) returned an error ({1}).", sPSqlCommand.CommandText, returnValue);
				throw new SPException(SPResource.GetString("UpdatedConcurrencyException"));
			}
			ULS.SendTraceTag(3441431u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPField::UpdateSchemaXmlInWeb() site.SqlSession.ExecuteNonQuery({0}) successfully executed.", sPSqlCommand.CommandText);
		}
		if (!PushChangesToLists)
		{
			return;
		}
		ULS.SendTraceTag(3441432u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPField::UpdateSchemaXmlInWeb() Pushing field schema updates to all lists in the web.");
		bool flag = fldTitles != null && fldTitles.Count > 0;
		string text = web.ServerRelativeUrl;
		if (!text.EndsWith("/", StringComparison.Ordinal))
		{
			text += "/";
		}
		StringBuilder stringBuilder = new StringBuilder();
		SqlDataReader reader;
		using (GetSqlDataForPushdown(out reader))
		{
			using (reader)
			{
				bool flag2 = !bToggleSealed && SPLocalizationCollection.HasLocalizations(strXml);
				if (reader != null)
				{
					HybridDictionary hybridDictionary = new HybridDictionary();
					HybridDictionary hybridDictionary2 = null;
					HybridDictionary hybridDictionary3 = null;
					Guid guid = Guid.Empty;
					Guid guid2 = Guid.Empty;
					while (reader.Read())
					{
						Guid guid3 = (Guid)reader[0];
						Guid guid4 = (Guid)reader[1];
						if (guid2 != guid4)
						{
							hybridDictionary3 = new HybridDictionary();
						}
						hybridDictionary3[Id] = true;
						if (guid != guid3)
						{
							hybridDictionary2 = new HybridDictionary();
						}
						hybridDictionary2[guid4] = hybridDictionary3;
						guid2 = guid4;
						hybridDictionary[guid3] = hybridDictionary2;
						guid = guid3;
					}
					reader.Close();
					foreach (Guid key in hybridDictionary.Keys)
					{
						SPWeb sPWeb = Fields.Web.Site.OpenWeb(key);
						string text2 = sPWeb.ServerRelativeUrl;
						if (!text2.EndsWith("/", StringComparison.Ordinal))
						{
							text2 += "/";
						}
						string strOut = strXml;
						if (text == "/" || text2.StartsWith(text, StringComparison.OrdinalIgnoreCase))
						{
							if (flag2)
							{
								SPLocalizationCollection fieldLocalizations = sPWeb.GetFieldLocalizations(sPWeb.LanguageCulture);
								fieldLocalizations.Localize(strXml, out strOut);
							}
							hybridDictionary2 = hybridDictionary[key] as HybridDictionary;
							foreach (Guid key2 in hybridDictionary2.Keys)
							{
								try
								{
									SPList sPList = sPWeb.Lists[key2];
									if (sPList.HasExternalDataSource)
									{
										continue;
									}
									hybridDictionary3 = hybridDictionary2[key2] as HybridDictionary;
									SPFieldCollection fields = sPList.Fields;
									foreach (Guid key3 in hybridDictionary3.Keys)
									{
										try
										{
											SPField sPField = fields[key3];
											bool indexed = sPField.Indexed;
											if (bToggleSealed)
											{
												sPField.Sealed = Sealed;
											}
											else if (sPList.BaseType == SPBaseType.DocumentLibrary)
											{
												SPFieldMultiLineText sPFieldMultiLineText = sPField as SPFieldMultiLineText;
												SPFieldMultiLineText sPFieldMultiLineText2 = this as SPFieldMultiLineText;
												if (sPFieldMultiLineText != null && !sPFieldMultiLineText.RichText && (bRichText || (sPFieldMultiLineText2 != null && sPFieldMultiLineText2.RichText)))
												{
													sPFieldMultiLineText.SchemaXml = strOut;
													sPFieldMultiLineText.RichText = false;
													sPFieldMultiLineText.Update();
												}
												else
												{
													if (flag)
													{
														strOut = FixFormula(sPList, strOut, strFmla, fldTitles, fids);
													}
													sPField.SchemaXml = strOut;
												}
											}
											else
											{
												if (flag)
												{
													strOut = FixFormula(sPList, strOut, strFmla, fldTitles, fids);
												}
												sPField.SchemaXml = strOut;
											}
											if (sPField is SPFieldComputed)
											{
												sPField = sPField.Fields[sPField.Id];
												if (sPField.FixFieldRefs())
												{
													sPField.SchemaXml = sPField.SchemaXml;
												}
											}
											if (indexed && !sPField.Fields[sPField.Id].Indexed && sPField.Indexable)
											{
												sPField = sPField.Fields[sPField.Id];
												sPField.Indexed = true;
												sPField.Update();
											}
										}
										catch (SPException ex)
										{
											stringBuilder.AppendFormat("{0} : {1}\n", sPList.RootFolderUrl, ex.Message);
										}
										catch (ArgumentException ex2)
										{
											stringBuilder.AppendFormat("{0} : {1}\n", sPList.RootFolderUrl, ex2.Message);
										}
									}
								}
								catch (SPException ex3)
								{
									if (ex3.ErrorCode != -2130575322)
									{
										throw;
									}
								}
							}
						}
						sPWeb.Close();
					}
				}
				else
				{
					ULS.SendTraceTag(3441433u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPField::UpdateSchemaXmlInWeb() using (SPSqlCommand cmd = GetSqlDataForPushdown(out rdr)) failed!! rdr is NULL.");
				}
			}
		}
		if (stringBuilder.Length > 0)
		{
			throw new SPException(stringBuilder.ToString());
		}
	}

	private SPSqlCommand GetSqlDataForPushdown(out SqlDataReader reader)
	{
		SPSite site = Fields.Web.Site;
		SqlSession sqlSession = site.SqlSession;
		SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_ListsUsingFieldTemplate(site.ID, Id.ToByteArray(), SPBaseFieldId.BaseTypesFromFieldId(Id));
		reader = sqlSession.ExecuteReader(sPSqlCommand);
		return sPSqlCommand;
	}

	private string FixFormula(SPList list, string strXml, string strFmla, List<string> fldTitles, List<Guid> fids)
	{
		string text = strFmla;
		bool flag = false;
		Dictionary<Guid, bool> dictionary = null;
		for (int i = 0; i < fids.Count; i++)
		{
			Guid guid = fids[i];
			SPField sPField = null;
			SPAddFieldOptions op = SPAddFieldOptions.AddToAllContentTypes;
			sPField = list.Fields.GetFieldById(guid, bThrowException: false);
			if (sPField == null)
			{
				if (dictionary == null)
				{
					dictionary = new Dictionary<Guid, bool>();
					op = ((!list.ContentTypesEnabled) ? SPAddFieldOptions.AddToDefaultContentType : SPAddFieldOptions.AddToAllContentTypes);
					op |= SPAddFieldOptions.AddFieldInternalNameHint;
				}
				SPField sPField2 = list.ParentWeb.AvailableFields[guid];
				list.ProvisionField(sPField2, op, bRecurAllowed: true, bAddToDefaultView: false, dictionary);
				sPField = list.Fields.GetFieldById(guid, bThrowException: false);
				if (sPField2.Title != sPField2.InternalName)
				{
					flag = true;
				}
			}
			if (sPField != null)
			{
				text = text.Replace("[" + fldTitles[i] + "]", "[" + sPField.Title + "]");
				flag = true;
			}
		}
		if (flag)
		{
			XmlDocument xmlDocument = new XmlDocument();
			using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(strXml)))
			{
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlDocument.Load(xmlTextReader);
			}
			if (xmlDocument.DocumentElement.SelectSingleNode("Formula") is XmlElement xmlElement)
			{
				xmlElement.InnerText = text;
			}
			return xmlDocument.DocumentElement.OuterXml;
		}
		return strXml;
	}

	private static string ParseOneFieldFormula(string strFmla, string strInvalid, string strBadName)
	{
		int num = strInvalid.IndexOf(strBadName);
		int startIndex = num + strBadName.Length;
		string text = strInvalid.Substring(startIndex).Replace(" ", string.Empty);
		int num2 = text.Length;
		int num3 = strFmla.Length - 1;
		while (num2 > 0 && num3 > 0)
		{
			if (strFmla[num3] != ' ')
			{
				num2--;
			}
			num3--;
		}
		string text2 = strFmla.Substring(num, num3 - num + 1);
		text2 = text2.Trim();
		if (text2.StartsWith("[") && text2.EndsWith("]"))
		{
			return strFmla;
		}
		return strFmla.Substring(0, num) + "[" + text2 + "]" + strFmla.Substring(num3 + 1);
	}

	private static string GetConvertedFormula(SPWeb web, string strFmla)
	{
		string bstrString = "<Fields></Fields>";
		return web.Request.CallCalcEngine(0, web.Url, null, strFmla, bstrString);
	}

	internal static string GetFormulaBadColumnNameToken(SPWeb web)
	{
		string convertedFormula = GetConvertedFormula(web, "=nosuchfield");
		if (convertedFormula.StartsWith("="))
		{
			return convertedFormula.Substring(1);
		}
		return convertedFormula;
	}

	internal static string ResolveFormulaFieldName(SPWeb web, string strFmla, string strInvalidIn, string strBadNameIn)
	{
		string result = strFmla;
		string text = (string.IsNullOrEmpty(strInvalidIn) ? GetConvertedFormula(web, strFmla) : strInvalidIn);
		string text2 = strBadNameIn;
		if (string.IsNullOrEmpty(text2))
		{
			text2 = GetFormulaBadColumnNameToken(web);
		}
		int num = text.IndexOf(text2);
		int num2 = 0;
		if (num >= 0)
		{
			num2 = text.IndexOf(text2, num + text2.Length);
			if (num2 < 0)
			{
				return ParseOneFieldFormula(strFmla, text, text2);
			}
			string text3 = "=" + text.Substring(num2);
			string text4 = "=" + strFmla.Substring(num);
			while (text4.Length > 1 && GetConvertedFormula(web, text4) != text3)
			{
				text4 = "=" + text4.Substring(2);
			}
			if (text4.Length > 1)
			{
				string strInvalid = text.Substring(0, text.Length - text3.Length + 1);
				string strFmla2 = strFmla.Substring(0, strFmla.Length - text4.Length + 1);
				result = ParseOneFieldFormula(strFmla2, strInvalid, text2) + ResolveFormulaFieldName(web, text4, text3, text2).Substring(1);
			}
		}
		return result;
	}

	private static string RemoveparenthesisFromFormula(string strFmla)
	{
		StringBuilder stringBuilder = new StringBuilder(strFmla.Length);
		int num = 0;
		foreach (char c in strFmla)
		{
			if (c == '[')
			{
				num++;
			}
			if (c == ']')
			{
				num--;
			}
			if (num == 0 && (c == '(' || c == ')'))
			{
				stringBuilder.Append(' ');
			}
			else
			{
				stringBuilder.Append(c);
			}
		}
		return stringBuilder.ToString();
	}

	internal static string ParseFormula(SPWeb web, string strFmlaIn, List<Guid> fids, List<string> fldTitles)
	{
		return ParseFormula(web, strFmlaIn, fids, fldTitles, null);
	}

	private static IEnumerable<string> GetTokensFromFormula(string strFmla)
	{
		SPFarm farm = SPFarm.Local;
		bool bDisableOfficeMain1730198Fix = false;
		if (farm != null && farm.ServerDebugFlags.Contains(2007))
		{
			bDisableOfficeMain1730198Fix = true;
		}
		if (!bDisableOfficeMain1730198Fix)
		{
			foreach (Match match in s_regexCalcToken.Matches(strFmla))
			{
				string fieldNameToLookUp = match.Value;
				if (fieldNameToLookUp.Length > 2 && fieldNameToLookUp[0] == '"' && fieldNameToLookUp[fieldNameToLookUp.Length - 1] == '"')
				{
					ULS.SendTraceTag(6821843u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Skipping token {0} in formula", fieldNameToLookUp);
				}
				else if (fieldNameToLookUp.Length > 2 && fieldNameToLookUp[0] == '[' && fieldNameToLookUp[fieldNameToLookUp.Length - 1] == ']')
				{
					ULS.SendTraceTag(6821844u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "Returning delimited token {0} in formula", fieldNameToLookUp);
					yield return fieldNameToLookUp.Substring(1, fieldNameToLookUp.Length - 2);
				}
				else
				{
					ULS.SendTraceTag(6821845u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Returning undelimited token {0} in formula", fieldNameToLookUp);
					yield return fieldNameToLookUp;
				}
			}
			yield break;
		}
		int ichStart = 0;
		int ichEnd = 0;
		while (ichStart >= 0 && ichEnd >= 0)
		{
			ichStart = strFmla.IndexOf('[', ichEnd);
			if (ichStart >= ichEnd)
			{
				ichEnd = strFmla.IndexOf(']', ichStart);
				if (ichEnd > ichStart)
				{
					string fieldNameToLookUp2 = strFmla.Substring(ichStart + 1, ichEnd - ichStart - 1);
					ULS.SendTraceTag(6821846u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "Returning delimited token {0} in formula", fieldNameToLookUp2);
					yield return fieldNameToLookUp2;
				}
			}
		}
	}

	internal static string ParseFormula(SPWeb web, string strFmlaIn, List<Guid> fids, List<string> fldTitles, List<string> fldInternalNames)
	{
		string strFmla = RemoveparenthesisFromFormula(strFmlaIn);
		strFmla = ResolveFormulaFieldName(web, strFmla, null, null);
		SPFieldCollection availableFields = web.AvailableFields;
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<Fields>");
		foreach (string item in GetTokensFromFormula(strFmla))
		{
			SPField sPField = availableFields.GetFieldByDisplayName(item, bThrowException: false);
			if (sPField == null)
			{
				sPField = availableFields.GetFieldByInternalName(item, bThrowException: false);
			}
			if (sPField == null)
			{
				continue;
			}
			if (sPField.Hidden && !(sPField is SPFieldCalculated))
			{
				SPField sPField2 = null;
				foreach (SPField item2 in availableFields)
				{
					if (sPField.Title == item2.Title && (!item2.Hidden || item2 is SPFieldCalculated))
					{
						sPField2 = item2;
						break;
					}
				}
				if (sPField2 != null && sPField2 != sPField)
				{
					sPField = sPField2;
				}
			}
			fids?.Add(sPField.Id);
			fldTitles?.Add(sPField.Title);
			fldInternalNames?.Add(sPField.InternalName);
			stringBuilder.Append(sPField.SchemaXml);
		}
		stringBuilder.Append("</Fields>");
		return stringBuilder.ToString();
	}

	internal virtual int Compare(string lhs, string rhs, params object[] argsRest)
	{
		return string.Compare(lhs, rhs, StringComparison.Ordinal);
	}

	internal virtual bool IsOperationSupported(SPDataCompOp op)
	{
		return false;
	}

	private static SPFieldTypeDefinition GetFieldTypeDefinitionForType(SPFieldCollection fields, string strType)
	{
		SPFieldTypeDefinitionCollection fieldTypeDefinitionCollection = fields.Web.FieldTypeDefinitionCollection;
		switch (strType)
		{
		case "LookupMulti":
			strType = "Lookup";
			break;
		case "UserMulti":
			strType = "User";
			break;
		case "Error":
			strType = "Invalid";
			break;
		}
		return fieldTypeDefinitionCollection[strType];
	}

	internal SPFieldType GetTypeOrBaseTypeIfTypeIsInvalid()
	{
		return GetTypeOrBaseTypeIfTypeIsInvalid(Fields, TypeAsString);
	}

	internal static SPFieldType GetTypeOrBaseTypeIfTypeIsInvalid(SPFieldCollection fields, string strType)
	{
		SPFieldType fieldType = GetFieldType(strType);
		if (fieldType == SPFieldType.Invalid)
		{
			try
			{
				SPFieldTypeDefinition fieldTypeDefinitionForType = GetFieldTypeDefinitionForType(fields, strType);
				if (fieldTypeDefinitionForType != null)
				{
					fieldType = GetFieldType(fieldTypeDefinitionForType.BaseRenderingTypeName);
				}
			}
			catch (ArgumentException)
			{
			}
		}
		return fieldType;
	}
}
