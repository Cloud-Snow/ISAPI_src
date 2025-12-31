using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.Serialization.Json;
using System.Security.Permissions;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy.Internal;
using Microsoft.SharePoint.Taxonomy.WebServices;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Taxonomy;

/// <summary>Represents a field of type managed field.</summary>
[ClientCallableType(ServerTypeId = "0831C0F3-C1B9-4d8a-A339-0160F42257B4", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class TaxonomyField : SPFieldLookup
{
	internal const string TAXONOMY_SINGLE_VALUE_TYPE = "TaxonomyFieldType";

	internal const string TAXONOMY_MULTI_VALUE_TYPE = "TaxonomyFieldTypeMulti";

	internal const string SSP_ID = "SspId";

	internal const string TERM_SET_ID = "TermSetId";

	internal const string ANCHOR_ID = "AnchorId";

	internal const string USER_CREATED = "UserCreated";

	internal const string OPEN = "Open";

	internal const string TEXT_FIELD = "TextField";

	internal const string IS_PATH_RENDERED = "IsPathRendered";

	internal const string TARGET_URL_TEMPLATE = "TargetTemplate";

	internal const string CREATE_VALUES_IN_EDIT_FORM = "CreateValuesInEditForm";

	internal const string IS_KEYWORD = "IsKeyword";

	internal const string FILTER_ASSEMBLY = "FilterAssemblyStrongName";

	internal const string FILTER_CLASS = "FilterClassName";

	internal const string FILTER_METHOD = "FilterMethodName";

	internal const string FILTER_JAVASCRIPT = "FilterJavascriptProperty";

	internal const string PATH = "Path";

	internal const string TERM = "Term";

	internal const string MUI_STRING = "$Resources:core,Language;";

	internal const string CATCH_ALL_DATA = "CatchAllData";

	internal const string CATCH_ALL_LABEL_DATA = "CatchAllDataLabel";

	internal const string CATCH_ALL_INTERNAL_NAME = "TaxCatchAll";

	internal const string CATCH_ALL_LABEL_INTERNAL_NAME = "TaxCatchAllLabel";

	internal const string KEYWORD_INTERNAL_NAME = "TaxKeyword";

	internal const string WSS_KEYWORD_INTERNAL_NAME = "Keywords";

	internal const string KEYWORD_HT_INTERNAL_NAME = "TaxKeywordTaxHTField";

	internal const string KEYWORD_GUID = "{23F27201-BEE3-471e-B2E7-B64FD8B7CA38}";

	internal const string TERM_ID_COLUMN = "IdForTerm";

	internal const string TERM_STORE_ID_COLUMN = "IdForTermStore";

	internal const string TERM_TITLE_COLUMN = "Title";

	internal const string TERM_SET_ID_COLUMN = "IdForTermSet";

	internal const string HIDDEN_TEXT_FIELD_INTERNAL_EXTENSION = "TaxHTField";

	internal const string HIDDEN_TEXT_FIELD_EXTENSION = "_";

	internal const string HIDDEN_LIST_ID = "TaxonomyHiddenList";

	private const string CREATED_TERM_SET_GROUP_NAME = "Termsets Created for a Column";

	private const string CREATED_TERM_SET_GROUP_PROPERTY = "Termsets Created for a Column";

	internal const string UNVALIDATED_GUID = "11111111-1111-1111-1111-111111111111";

	internal const string NEW_TERM_GUID = "22222222-2222-2222-2222-222222222222";

	internal const string SERVER_KEYWORDS_UPDATE = ";#";

	private const int MAX_PATH_LENGTH = 255;

	private const int FILTERING_PAGE_SIZE = 20;

	private const int DEFAULT_MERGED_TERM_LIMIT = 100;

	private const int DEFAULT_DESCENDENTS_LIMIT = 500;

	internal const int TP_E_VERSIONCONFLICT = -2130575339;

	internal const int TP_E_MD_VERSION_CONFLICT = -2130575305;

	private const string IsPublishingCatalogPropertyKey = "IsPublishingCatalog";

	private const string TrueString = "true";

	internal static Guid HashTagsFieldGuid = new Guid("333B1BC2-0532-4872-96F1-BBBDEAD35A56");

	internal static Guid HashTagsHTFieldId = new Guid("790722E8-F13C-4F84-90B2-36161BFE7873");

	private static Dictionary<int, Dictionary<string, Dictionary<string, string>>> newFieldProperties;

	private Guid sspId;

	private Guid termSetId;

	private Guid anchorId;

	private bool userCreated;

	private bool open;

	private Guid textField = Guid.Empty;

	private bool isPathRendered;

	private bool isKeyword;

	private string targetTemplate;

	private bool createValuesInEditForm;

	private SPFieldCollection fieldsCollection;

	private Dictionary<string, object> fieldSchema;

	internal static readonly Guid INVALID_GUID = Guid.Empty;

	private static ThreadSafeDictionary<Guid, Guid> lookupListIDs = new ThreadSafeDictionary<Guid, Guid>();

	private static Guid catalogPublishingFeatureId = new Guid("151D22D9-95A8-4904-A0A3-22E4DB85D1E0");

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl" />.</returns>
	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	public override SPMobileBaseFieldControl FieldRenderingMobileControl => new MobileTaxonomyField();

	/// <returns>Returns <see cref="T:System.Object" />.</returns>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public override object DefaultValueTyped
	{
		get
		{
			if (DefaultValue != null && (DefaultValue == null || !string.IsNullOrEmpty(DefaultValue)))
			{
				if (AllowMultipleValues)
				{
					return new TaxonomyFieldValueCollection(DefaultValue, this);
				}
				return new TaxonomyFieldValue(DefaultValue, this);
			}
			return null;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public override bool AllowMultipleValues
	{
		get
		{
			return base.AllowMultipleValues;
		}
		set
		{
			base.AllowMultipleValues = value;
			if (value)
			{
				base.TypeAsString = "TaxonomyFieldTypeMulti";
			}
			else
			{
				base.TypeAsString = "TaxonomyFieldType";
			}
		}
	}

	/// <returns>Returns <see cref="T:System.Type" />.</returns>
	public override Type FieldValueType
	{
		get
		{
			if (!AllowMultipleValues)
			{
				return typeof(TaxonomyFieldValue);
			}
			return typeof(TaxonomyFieldValueCollection);
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.WebControls.BaseFieldControl" />.</returns>
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			BaseFieldControl baseFieldControl = new TaxonomyFieldControl();
			baseFieldControl.FieldName = base.InternalName;
			return baseFieldControl;
		}
	}

	public override string JSLink => "SP.UI.Taxonomy.js|SP.UI.Rte.js(d)|SP.Taxonomy.js(d)|ScriptForWebTaggingUI.js(d)";

	/// <returns>Returns <see cref="T:System.Guid" />.</returns>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public Guid SspId
	{
		get
		{
			if (IsKeyword)
			{
				try
				{
					TaxonomySession taxonomySession = new TaxonomySession(Site);
					return taxonomySession.DefaultKeywordsTermStore?.Id ?? Guid.Empty;
				}
				catch (ArgumentException)
				{
					return Guid.Empty;
				}
				catch (SPException)
				{
					return Guid.Empty;
				}
				catch (Exception)
				{
					return Guid.Empty;
				}
			}
			return sspId;
		}
		set
		{
			if (base.Id == Guid.Empty)
			{
				SaveNewFieldProperty("SspId", value.ToString());
			}
			sspId = value;
		}
	}

	public static char TaxonomyGuidLabelDelimiter => '|';

	public static char TaxonomyMultipleTermDelimiter => ';';

	public static char TaxonomyTermPathDelimiter => ';';

	/// <returns>Returns <see cref="T:System.Guid" />.</returns>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public Guid TermSetId
	{
		get
		{
			if (IsKeyword)
			{
				try
				{
					TaxonomySession taxonomySession = new TaxonomySession(Site);
					TermStore defaultKeywordsTermStore = taxonomySession.DefaultKeywordsTermStore;
					if (defaultKeywordsTermStore != null && defaultKeywordsTermStore.KeywordsTermSet != null)
					{
						return defaultKeywordsTermStore.KeywordsTermSet.Id;
					}
					return Guid.Empty;
				}
				catch (ArgumentException)
				{
					return Guid.Empty;
				}
				catch (SPException)
				{
					return Guid.Empty;
				}
			}
			return termSetId;
		}
		set
		{
			if (base.Id == Guid.Empty)
			{
				SaveNewFieldProperty("TermSetId", value.ToString());
			}
			termSetId = value;
		}
	}

	/// <returns>Returns <see cref="T:System.Guid" />.</returns>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public Guid AnchorId
	{
		get
		{
			return anchorId;
		}
		set
		{
			if (base.Id == Guid.Empty)
			{
				SaveNewFieldProperty("AnchorId", value.ToString());
			}
			anchorId = value;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public bool UserCreated
	{
		get
		{
			return userCreated;
		}
		set
		{
			if (base.Id == Guid.Empty)
			{
				SaveNewFieldProperty("UserCreated", value.ToString());
			}
			userCreated = value;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public bool Open
	{
		get
		{
			return open;
		}
		set
		{
			if (base.Id == Guid.Empty)
			{
				SaveNewFieldProperty("Open", value.ToString());
			}
			open = value;
		}
	}

	/// <returns>Returns <see cref="T:System.Guid" />.</returns>
	[ClientCallableProperty(SetProperty = false, ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public Guid TextField
	{
		get
		{
			if (isKeyword)
			{
				return new Guid("{1390a86a-23da-45f0-8efe-ef36edadfb39}");
			}
			return textField;
		}
		set
		{
			textField = value;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public bool IsTermSetValid => ValidateTermSetId(TermSetId);

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public bool IsAnchorValid
	{
		get
		{
			if (isKeyword || anchorId == Guid.Empty)
			{
				return true;
			}
			try
			{
				TaxonomySession taxonomySession = new TaxonomySession(Site);
				TermStore termStore = taxonomySession.TermStores[SspId];
				TermSet termSet = termStore.GetTermSet(termSetId);
				if (termSet != null)
				{
					Term term = termSet.GetTerm(anchorId);
					return term != null;
				}
				return false;
			}
			catch (ArgumentOutOfRangeException)
			{
				return false;
			}
		}
	}

	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public string TargetTemplate
	{
		get
		{
			return targetTemplate;
		}
		set
		{
			if (base.Id == Guid.Empty)
			{
				SaveNewFieldProperty("TargetTemplate", value);
			}
			targetTemplate = value;
		}
	}

	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public bool CreateValuesInEditForm
	{
		get
		{
			return createValuesInEditForm;
		}
		set
		{
			if (base.Id == Guid.Empty)
			{
				SaveNewFieldProperty("CreateValuesInEditForm", value.ToString());
			}
			createValuesInEditForm = value;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public bool IsPathRendered
	{
		get
		{
			return isPathRendered;
		}
		set
		{
			if (base.Id == Guid.Empty)
			{
				SaveNewFieldProperty("IsPathRendered", value.ToString());
			}
			if (value)
			{
				base.LookupField = "Path$Resources:core,Language;";
			}
			else
			{
				base.LookupField = "Term$Resources:core,Language;";
			}
			isPathRendered = value;
		}
	}

	internal SPList List => base.ParentList;

	internal SPWeb Web
	{
		get
		{
			if (Fields != null && Fields.Web != null)
			{
				return Fields.Web;
			}
			return null;
		}
	}

	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public bool IsKeyword
	{
		get
		{
			if (!isKeyword)
			{
				return base.Id == new Guid("{23F27201-BEE3-471e-B2E7-B64FD8B7CA38}");
			}
			return true;
		}
		internal set
		{
			if (value)
			{
				AllowMultipleValues = true;
				Open = true;
			}
			if (base.Id == Guid.Empty)
			{
				SaveNewFieldProperty("IsKeyword", value.ToString());
			}
			isKeyword = value;
		}
	}

	private SPFieldCollection Fields => fieldsCollection;

	private SPSite Site
	{
		get
		{
			if (Fields != null && Fields.Web != null && Fields.Web.Site != null)
			{
				return fieldsCollection.Web.Site;
			}
			return null;
		}
	}

	private static int ConnectionId => Thread.CurrentThread.GetHashCode();

	private static Dictionary<int, Dictionary<string, Dictionary<string, string>>> NewFieldPropertyAccesor
	{
		get
		{
			if (newFieldProperties == null)
			{
				newFieldProperties = new Dictionary<int, Dictionary<string, Dictionary<string, string>>>();
			}
			return newFieldProperties;
		}
	}

	/// <param name="fields"></param>
	/// <param name="fieldName"></param>
	public TaxonomyField(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
		Initialize(fields);
	}

	/// <param name="fields"></param>
	/// <param name="typeName"></param>
	/// <param name="displayName"></param>
	public TaxonomyField(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
		Initialize(fields);
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	/// <param name="value"></param>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public override string GetFieldValueAsText(object value)
	{
		if (value == null)
		{
			return string.Empty;
		}
		if (value is TaxonomyFieldValue taxonomyFieldValue)
		{
			return taxonomyFieldValue.Label;
		}
		if (value is TaxonomyFieldValueCollection taxonomyFieldValueCollection)
		{
			StringBuilder stringBuilder = new StringBuilder();
			bool flag = true;
			foreach (TaxonomyFieldValue item in taxonomyFieldValueCollection)
			{
				if (flag)
				{
					flag = false;
				}
				else
				{
					stringBuilder.Append(';');
				}
				stringBuilder.Append(GetFieldValueAsText(item));
			}
			return stringBuilder.ToString();
		}
		ULS.SendTraceTag(829978486u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Unknown object passed to GetFieldValueAsText");
		throw new ArgumentException();
	}

	public override string RenderFieldValueAsJson(object value)
	{
		string text = null;
		if (value != null)
		{
			object fieldValue = GetFieldValue(value.ToString());
			if (fieldValue != null)
			{
				GetValidatedString(fieldValue);
				byte[] array = null;
				if (AllowMultipleValues)
				{
					if (fieldValue is TaxonomyFieldValueCollection graph)
					{
						using MemoryStream memoryStream = new MemoryStream();
						DataContractJsonSerializer dataContractJsonSerializer = new DataContractJsonSerializer(typeof(TaxonomyFieldValueCollection));
						dataContractJsonSerializer.WriteObject(memoryStream, graph);
						array = memoryStream.ToArray();
					}
				}
				else if (fieldValue is TaxonomyFieldValue graph2)
				{
					using MemoryStream memoryStream2 = new MemoryStream();
					DataContractJsonSerializer dataContractJsonSerializer2 = new DataContractJsonSerializer(typeof(TaxonomyFieldValueCollection));
					dataContractJsonSerializer2.WriteObject(memoryStream2, graph2);
					array = memoryStream2.ToArray();
				}
				text = Encoding.UTF8.GetString(array, 0, array.Length);
			}
		}
		if (string.IsNullOrEmpty(text))
		{
			text = "\"\"";
		}
		return text;
	}

	public override object ValidateAndParseValue(SPListItem item, string value)
	{
		CommonUtilities.ConfirmNotNull(item, "item");
		if (string.IsNullOrEmpty(value))
		{
			if (base.Required)
			{
				throw new SPFieldValidationException(SPResource.GetString(CultureInfo.CurrentUICulture, "MissingRequiredField"));
			}
			if (AllowMultipleValues)
			{
				SetFieldValue(item, new TaxonomyFieldValueCollection(this));
			}
			else
			{
				SetFieldValue(item, new TaxonomyFieldValue(this));
			}
		}
		else
		{
			string text;
			using (TaxonomyWebTaggingControl taxonomyWebTaggingControl = new TaxonomyWebTaggingControl())
			{
				taxonomyWebTaggingControl.ScopeToField(this);
				taxonomyWebTaggingControl.Text = value;
				if (!taxonomyWebTaggingControl.Validate(out var reason))
				{
					throw new SPFieldValueException(item, this, reason);
				}
				text = taxonomyWebTaggingControl.Text;
			}
			if (AllowMultipleValues)
			{
				TaxonomyFieldValueCollection taxonomyFieldValueCollection = new TaxonomyFieldValueCollection(this);
				taxonomyFieldValueCollection.PopulateFromLabelGuidPairs(text);
				SetFieldValue(item, taxonomyFieldValueCollection);
			}
			else
			{
				TaxonomyFieldValue taxonomyFieldValue = new TaxonomyFieldValue(this);
				taxonomyFieldValue.PopulateFromLabelGuidPair(text);
				SetFieldValue(item, taxonomyFieldValue);
			}
		}
		return item[base.Id];
	}

	public override object GetFieldValueForClientRender(SPItem item, SPControlMode mode)
	{
		if (item != null)
		{
			switch (mode)
			{
			case SPControlMode.Invalid:
				break;
			case SPControlMode.Display:
				return GetFieldValueAsText(item[base.InternalName]);
			case SPControlMode.Edit:
				return item[base.InternalName]?.ToString();
			default:
				return DefaultValueTyped.ToString();
			}
		}
		return string.Empty;
	}

	/// <returns>Returns <see cref="T:System.Object" />.</returns>
	/// <param name="value"></param>
	public override object GetFieldValue(string value)
	{
		if (AllowMultipleValues)
		{
			if (IsKeyword && !string.IsNullOrEmpty(value) && value.Equals(";#"))
			{
				return value;
			}
			return InternalGetFieldValueAsTaxonomyFieldValueCollection(value);
		}
		return InternalGetFieldValueAsTaxonomyFieldValue(value);
	}

	private TaxonomyFieldValueCollection InternalGetFieldValueAsTaxonomyFieldValueCollection(string value)
	{
		if (string.IsNullOrEmpty(value) || value.Contains(";#"))
		{
			return new TaxonomyFieldValueCollection(value, this);
		}
		TaxonomyFieldValueCollection taxonomyFieldValueCollection = new TaxonomyFieldValueCollection(this);
		taxonomyFieldValueCollection.PopulateFromLabelGuidPairs(value);
		TaxonomyFieldValueCollection taxonomyFieldValueCollection2 = new TaxonomyFieldValueCollection(this);
		foreach (TaxonomyFieldValue item in taxonomyFieldValueCollection)
		{
			taxonomyFieldValueCollection2.Add(ValidateTaxonomyFieldValue(item));
		}
		return taxonomyFieldValueCollection2;
	}

	private TaxonomyFieldValue InternalGetFieldValueAsTaxonomyFieldValue(string value)
	{
		if (string.IsNullOrEmpty(value) || value.Contains(";#"))
		{
			return new TaxonomyFieldValue(value, this);
		}
		TaxonomyFieldValue taxonomyFieldValue = new TaxonomyFieldValue(this, throwException: false);
		taxonomyFieldValue.PopulateFromLabelGuidPair(value);
		return ValidateTaxonomyFieldValue(taxonomyFieldValue);
	}

	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	internal TaxonomyFieldValue GetFieldValueAsTaxonomyFieldValue(string value)
	{
		return InternalGetFieldValueAsTaxonomyFieldValue(value);
	}

	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	internal TaxonomyFieldValueCollection GetFieldValueAsTaxonomyFieldValueCollection(string value)
	{
		if (AllowMultipleValues)
		{
			return InternalGetFieldValueAsTaxonomyFieldValueCollection(value);
		}
		throw new InvalidOperationException(Resources.GetString("ErrorTaxFieldDoesNotAllowingMultipleValues"));
	}

	/// <param name="item"></param>
	/// <param name="term"></param>
	public void SetFieldValue(SPListItem item, Term term)
	{
		SetFieldValue(item, term, -1);
	}

	/// <param name="item"></param>
	/// <param name="term"></param>
	/// <param name="lcid"></param>
	[ClientCallable(Name = "SetFieldValueByTerm", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public void SetFieldValue(SPListItem item, Term term, int lcid)
	{
		if (item != null && term != null)
		{
			if (AllowMultipleValues)
			{
				Collection<Term> collection = new Collection<Term>();
				collection.Add(term);
				SetFieldValue(item, collection, lcid);
			}
			else
			{
				int effectiveLcid = GetEffectiveLcid(lcid, term.TermStore);
				string text = term.GetDefaultLabel(effectiveLcid) + TaxonomyGuidLabelDelimiter + term.Id;
				TaxonomyFieldValue taxonomyFieldValue = new TaxonomyFieldValue(this);
				taxonomyFieldValue.PopulateFromLabelGuidPair(text);
				SetFieldValue(item, taxonomyFieldValue);
			}
			return;
		}
		throw new ArgumentException();
	}

	/// <param name="item"></param>
	/// <param name="terms"></param>
	public void SetFieldValue(SPListItem item, TermCollection terms)
	{
		CommonUtilities.ConfirmNotNull(terms, "terms");
		SetFieldValue(item, terms.InternalCollection);
	}

	public void SetFieldValue(SPListItem item, ICollection<Term> terms)
	{
		SetFieldValue(item, terms, -1);
	}

	/// <param name="item"></param>
	/// <param name="terms"></param>
	/// <param name="lcid"></param>
	[ClientCallable(Name = "SetFieldValueByTermCollection", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public void SetFieldValue(SPListItem item, TermCollection terms, int lcid)
	{
		CommonUtilities.ConfirmNotNull(terms, "terms");
		SetFieldValue(item, terms.InternalCollection, lcid);
	}

	[ClientCallable(Name = "SetFieldValueByCollection", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	internal void SetFieldValueCsom(SPListItem item, Collection<Term> terms, int lcid)
	{
		SetFieldValue(item, terms, lcid);
	}

	public void SetFieldValue(SPListItem item, ICollection<Term> terms, int lcid)
	{
		if (AllowMultipleValues && terms != null && item != null)
		{
			TaxonomyFieldValueCollection taxonomyFieldValueCollection = new TaxonomyFieldValueCollection(this);
			foreach (Term term in terms)
			{
				if (term != null)
				{
					int effectiveLcid = GetEffectiveLcid(lcid, term.TermStore);
					string text = term.GetDefaultLabel(effectiveLcid) + TaxonomyGuidLabelDelimiter + term.Id;
					TaxonomyFieldValue taxonomyFieldValue = new TaxonomyFieldValue(this);
					taxonomyFieldValue.PopulateFromLabelGuidPair(text);
					taxonomyFieldValueCollection.Add(taxonomyFieldValue);
				}
			}
			SetFieldValue(item, taxonomyFieldValueCollection);
			return;
		}
		throw new ArgumentException();
	}

	[ClientCallable(Name = "SetFieldValueByValue", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public void SetFieldValue(SPListItem item, TaxonomyFieldValue taxValue)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		if (taxValue == null)
		{
			throw new ArgumentNullException("taxValue");
		}
		TouchAllTaxonomyColumns(item);
		item[base.Id] = GetValidatedString(taxValue);
		item[TextField] = taxValue.ToString();
		ULS.SendTraceTag(3541057u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, string.Concat("FeatureUsageEvent: Item \"", item.ID, "\" has its taxonomy field \"", base.Id, "\" set to: ", item[base.Id]));
		SPUserEngagement.WriteLog("Taxonomy_SetSingleFieldValue");
	}

	private static void TouchAllTaxonomyColumns(SPListItem item)
	{
		foreach (SPField field in item.Fields)
		{
			if (field is TaxonomyField taxonomyField)
			{
				try
				{
					item[taxonomyField.Id] = item[taxonomyField.Id];
					item[taxonomyField.TextField] = item[taxonomyField.TextField];
				}
				catch (ArgumentException innerException)
				{
					throw new ArgumentOutOfRangeException(Resources.GetString("AllFieldsNotFetched"), innerException);
				}
			}
		}
	}

	[ClientCallable(Name = "SetFieldValueByValueCollection", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public void SetFieldValue(SPListItem item, TaxonomyFieldValueCollection taxValueCollection)
	{
		if (!AllowMultipleValues)
		{
			throw new NotSupportedException();
		}
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		if (taxValueCollection == null)
		{
			throw new ArgumentNullException("taxValueCollection");
		}
		TouchAllTaxonomyColumns(item);
		if (IsKeyword)
		{
			item[base.Id] = ";#";
		}
		else
		{
			item[base.Id] = GetValidatedString(taxValueCollection);
		}
		item[TextField] = taxValueCollection.ToString();
		ULS.SendTraceTag(3541058u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, string.Concat("FeatureUsageEvent: Item \"", item.ID, "\" has its taxonomy field \"", base.Id, "\" set to: ", item[base.Id]));
		SPUserEngagement.WriteLog("Taxonomy_SetMultiFieldValue");
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	/// <param name="value"></param>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public override string GetFieldValueAsHtml(object value)
	{
		if (value == null)
		{
			return string.Empty;
		}
		string text = value as string;
		StringBuilder stringBuilder = new StringBuilder();
		if (AllowMultipleValues)
		{
			if (value is TaxonomyFieldValueCollection taxonomyFieldValueCollection)
			{
				bool flag = true;
				foreach (TaxonomyFieldValue item in taxonomyFieldValueCollection)
				{
					if (flag)
					{
						flag = false;
					}
					else
					{
						stringBuilder.Append("; ");
					}
					stringBuilder.Append(item.Label);
				}
			}
			else if (text != null)
			{
				try
				{
					SPFieldLookupValueCollection sPFieldLookupValueCollection = new SPFieldLookupValueCollection(text);
					bool flag2 = true;
					foreach (SPFieldLookupValue item2 in sPFieldLookupValueCollection)
					{
						if (flag2)
						{
							flag2 = false;
						}
						else
						{
							stringBuilder.Append("; ");
						}
						stringBuilder.Append(SPHttpUtility.HtmlEncode(item2.LookupValue));
					}
				}
				catch (ArgumentException)
				{
					ULS.SendTraceTag(829978487u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Value used for display was not a string but not formed as a multi lookup");
					if (value != null)
					{
						stringBuilder.Append(value.ToString());
					}
				}
			}
			else
			{
				ULS.SendTraceTag(845511010u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Value used for display was not a taxonomy field value collection");
				if (value != null)
				{
					stringBuilder.Append(value.ToString());
				}
			}
		}
		else if (value is TaxonomyFieldValue taxonomyFieldValue)
		{
			stringBuilder.Append(taxonomyFieldValue.Label);
		}
		else if (text != null)
		{
			try
			{
				SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue(text);
				stringBuilder.Append(SPHttpUtility.HtmlEncode(sPFieldLookupValue.LookupValue));
			}
			catch (ArgumentException)
			{
				ULS.SendTraceTag(845511011u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Value used for display was not a string not formatted as a lookup");
				stringBuilder.Append(text);
			}
		}
		else
		{
			ULS.SendTraceTag(845511012u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Value used for display was not a taxonomy field value");
			if (value != null)
			{
				stringBuilder.Append(value.ToString());
			}
		}
		return stringBuilder.ToString();
	}

	internal TaxonomyFieldValue GetOrResolveUnvalidatedTaxonomyFieldvalue(TaxonomyFieldValue taxValue)
	{
		if (taxValue.TermGuid != "11111111-1111-1111-1111-111111111111")
		{
			throw new ArgumentException(Resources.GetString("ErrorTermAreadyValidated"), "taxValue.TermGuid");
		}
		TaxonomyFieldValue taxonomyFieldValue = null;
		TaxonomySession taxonomySession = new TaxonomySession(Site);
		TermStore termStore = null;
		termStore = ((!IsKeyword && !(TermSetId == SharedTermStore.HashTagsTermSetId)) ? taxonomySession.TermStores[SspId] : taxonomySession.DefaultKeywordsTermStore);
		TermCollection termCollection = null;
		if (IsKeyword)
		{
			termCollection = taxonomySession.GetTerms(taxValue.Label, -2, defaultLabelOnly: false, StringMatchOption.ExactMatch, 2, trimUnavailable: true, trimDeprecated: true);
		}
		else if (termStore != null)
		{
			termCollection = termStore.GetTerms(taxValue.Label, termStore.WorkingLanguage, defaultLabelOnly: false, StringMatchOption.ExactMatch, 2, trimUnavailable: true, trimDeprecated: true, excludeKeyword: false);
		}
		if (termCollection != null)
		{
			if (termCollection.Count == 1)
			{
				TaxonomyFieldValue taxonomyFieldValue2 = new TaxonomyFieldValue(this);
				taxonomyFieldValue2.Label = termCollection[0].GetDefaultLabel(termCollection[0].TermStore.WorkingLanguage);
				taxonomyFieldValue2.TermGuid = termCollection[0].Id.ToString();
				taxonomyFieldValue = ValidateTaxonomyFieldValue(taxonomyFieldValue2);
			}
			else if (termCollection.Count > 1)
			{
				taxonomyFieldValue = GetUnvalidatedTaxonomyFieldValue(taxValue.Label);
			}
			else if (termStore != null)
			{
				try
				{
					Term term = termStore.KeywordsTermSet.CreateTerm(taxValue.Label, termStore.WorkingLanguage);
					termStore.CommitAll();
					taxonomyFieldValue = new TaxonomyFieldValue(this);
					taxonomyFieldValue.Label = taxValue.Label;
					taxonomyFieldValue.TermGuid = term.Id.ToString();
					taxonomyFieldValue.WssId = AddTaxonomyGuidToWss(Site, term, isKeywordField: true);
				}
				catch (InvalidOperationException)
				{
					taxonomyFieldValue = GetUnvalidatedTaxonomyFieldValue(taxValue.Label);
				}
			}
			else
			{
				taxonomyFieldValue = GetUnvalidatedTaxonomyFieldValue(taxValue.Label);
			}
		}
		return taxonomyFieldValue;
	}

	internal TaxonomyFieldValue GetUnvalidatedTaxonomyFieldValue(string label)
	{
		TaxonomyFieldValue taxonomyFieldValue = new TaxonomyFieldValue(this);
		taxonomyFieldValue.Label = label;
		taxonomyFieldValue.TermGuid = "11111111-1111-1111-1111-111111111111";
		taxonomyFieldValue.WssId = AddInvalidTermToHiddenList(taxonomyFieldValue);
		return taxonomyFieldValue;
	}

	internal TaxonomyFieldValue ValidateTaxonomyFieldValue(TaxonomyFieldValue taxFieldValue)
	{
		if (string.IsNullOrEmpty(taxFieldValue.Label) && string.IsNullOrEmpty(taxFieldValue.TermGuid))
		{
			return null;
		}
		Guid termId;
		try
		{
			termId = new Guid(taxFieldValue.TermGuid);
		}
		catch (FormatException innerException)
		{
			throw new SPFieldValidationException(Resources.GetString("ErrorGuidForTermDidNotResolve"), innerException);
		}
		if (taxFieldValue.TermGuid == "11111111-1111-1111-1111-111111111111")
		{
			if (string.IsNullOrEmpty(taxFieldValue.Label))
			{
				if (taxFieldValue.WssId == -1)
				{
					return null;
				}
				return taxFieldValue;
			}
			return GetOrResolveUnvalidatedTaxonomyFieldvalue(taxFieldValue);
		}
		if (taxFieldValue.WssId == -1)
		{
			ULS.SendTraceTag(829978678u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Trying to validate WssId because it is unknown for the current value");
			if (GetWssIdsOfTerm(IsKeyword ? Guid.Empty : SspId, termId, out var itemIds))
			{
				taxFieldValue.WssId = itemIds[0];
			}
			else
			{
				TaxonomySession taxonomySession = new TaxonomySession(Site);
				Term term = null;
				try
				{
					TermStore termStore = ((!IsKeyword && !(TermSetId == SharedTermStore.HashTagsTermSetId)) ? taxonomySession.TermStores[SspId] : taxonomySession.DefaultKeywordsTermStore);
					if (IsKeyword)
					{
						term = taxonomySession.GetTerm(termId);
					}
					else if (termStore != null)
					{
						term = termStore.GetTerm(termSetId, termId);
					}
					if (term == null)
					{
						ULS.SendTraceTag(829978679u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "The term could not be found in the termstore");
						throw new SPFieldValidationException(Resources.GetString("ErrorGuidForTermDidNotResolve"));
					}
					taxFieldValue.WssId = AddTaxonomyGuidToWss(Fields.Web.Site, term, IsKeyword);
				}
				catch (ArgumentOutOfRangeException innerException2)
				{
					throw new SPFieldValidationException(Resources.GetString("ErrorGuidForTermDidNotResolve"), innerException2);
				}
			}
		}
		return taxFieldValue;
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	/// <param name="value"></param>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public override string GetValidatedString(object value)
	{
		if (AllowMultipleValues)
		{
			if (value is SPFieldLookupValueCollection sPFieldLookupValueCollection)
			{
				value = new TaxonomyFieldValueCollection(sPFieldLookupValueCollection.ToString(), this);
			}
			if (value is TaxonomyFieldValueCollection taxFieldCollection)
			{
				return ValidMultiTaxonomyFieldValue(taxFieldCollection);
			}
			if (IsKeyword)
			{
				string text = value as string;
				if (!string.IsNullOrEmpty(text) && text.Equals(";#"))
				{
					return text;
				}
			}
			ULS.SendTraceTag(845511013u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Trying to get a validated string on an unknwon object type: {0}", value);
			return string.Empty;
		}
		if (value is TaxonomyFieldValue taxFieldValue)
		{
			return ValidTaxonomyFieldValue(taxFieldValue);
		}
		if (value is int num)
		{
			TaxonomyFieldValue taxFieldValue2 = new TaxonomyFieldValue(num.ToString(CultureInfo.InvariantCulture), this);
			return ValidTaxonomyFieldValue(taxFieldValue2);
		}
		ULS.SendTraceTag(829978488u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Trying to get a validated string on an unknwon object type: {0}", value);
		return string.Empty;
	}

	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public override void Update()
	{
		SetCustomProperty("SspId", SspId.ToString());
		SetCustomProperty("AnchorId", AnchorId.ToString());
		SetCustomProperty("UserCreated", UserCreated);
		SetCustomProperty("Open", Open);
		SetCustomProperty("TextField", TextField.ToString("B"));
		SetCustomProperty("IsPathRendered", IsPathRendered);
		SetCustomProperty("CreateValuesInEditForm", CreateValuesInEditForm);
		SetCustomProperty("TargetTemplate", TargetTemplate);
		SetCustomProperty("IsKeyword", IsKeyword);
		if (!IsKeyword)
		{
			SetCustomProperty("TermSetId", TermSetId.ToString());
			SetCustomProperty("FilterAssemblyStrongName", Assembly.GetExecutingAssembly().FullName);
			SetCustomProperty("FilterClassName", GetType().ToString());
			SetCustomProperty("FilterMethodName", "GetFilteringHtml");
			SetCustomProperty("FilterJavascriptProperty", "FilteringJavascript");
		}
		else
		{
			SetCustomProperty("TermSetId", Guid.Empty.ToString());
		}
		base.Update();
	}

	private void OnAddedToList(SPList list)
	{
		bool allowUnsafeUpdates = list.ParentWeb.AllowUnsafeUpdates;
		try
		{
			ULS.SendTraceTag(1634165303u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Adding hidden text field to list from content type");
			try
			{
				SPField sPField = list.Fields[TextField];
			}
			catch (ArgumentException)
			{
				ULS.SendTraceTag(1634165304u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Hidden list column for taxonomy field did not exist");
				AddHiddenTextField(list.Fields);
			}
			try
			{
				SPField sPField2 = list.Fields[new Guid("{F3B0ADF9-C1A2-4b02-920D-943FBA4B3611}")];
			}
			catch (ArgumentException)
			{
				try
				{
					SPField sPField = list.ParentWeb.Fields[new Guid("{F3B0ADF9-C1A2-4b02-920D-943FBA4B3611}")];
					list.Fields.Add(sPField);
				}
				catch (ArgumentException)
				{
					ULS.SendTraceTag(1634165305u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Taxonomy Catch All Field did not exist in the site columns");
				}
			}
		}
		finally
		{
			list.ParentWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
		}
	}

	/// <param name="contentType"></param>
	public override void OnDeletingFromContentType(SPContentType contentType)
	{
		base.OnDeletingFromContentType(contentType);
		contentType?.FieldLinks.Delete(TextField);
	}

	/// <param name="contentType"></param>
	public override void OnAddingToContentType(SPContentType contentType)
	{
		base.OnAddingToContentType(contentType);
		ULS.SendTraceTag(829978489u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Adding hidden text field to content type");
		if (contentType != null)
		{
			if (contentType.ParentWeb != null && contentType.ParentWeb.AvailableFields != null && contentType.FieldLinks != null)
			{
				SPField sPField = null;
				if (contentType.ParentList != null && !contentType.ParentList.AllowContentTypes)
				{
					OnAddedToList(contentType.ParentList);
					return;
				}
				try
				{
					sPField = contentType.ParentWeb.AvailableFields[TextField];
				}
				catch (ArgumentException)
				{
					if (contentType.ParentList != null)
					{
						try
						{
							sPField = contentType.ParentList.Fields[TextField];
						}
						catch (ArgumentException)
						{
						}
					}
					if (sPField == null)
					{
						ULS.SendTraceTag(846231863u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Hidden site column for taxonomy field did not exist");
						string strName = AddHiddenTextField(contentType.ParentWeb.Fields);
						sPField = contentType.ParentWeb.Fields.GetFieldByInternalName(strName);
					}
				}
				if (contentType.FieldLinks[sPField.Id] == null)
				{
					contentType.FieldLinks.Add(new SPFieldLink(sPField));
				}
				if (contentType.FieldLinks[new Guid("{F3B0ADF9-C1A2-4b02-920D-943FBA4B3611}")] == null)
				{
					try
					{
						sPField = contentType.ParentWeb.AvailableFields[new Guid("{F3B0ADF9-C1A2-4b02-920D-943FBA4B3611}")];
						contentType.FieldLinks.Add(new SPFieldLink(sPField));
					}
					catch (ArgumentException)
					{
						ULS.SendTraceTag(943027047u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Taxonomy Catch All Field did not exist in the site columns");
					}
				}
			}
			else
			{
				ULS.SendTraceTag(1668184372u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Content not initialized properly OnAddedToContentType");
			}
		}
		else
		{
			ULS.SendTraceTag(895903083u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Content type was null OnAddedToContentType");
		}
	}

	private string AddHiddenTextField(SPFieldCollection fields)
	{
		int num = 0;
		while (fields.ContainsField(base.Title + "_" + num.ToString(CultureInfo.InvariantCulture)))
		{
			num = checked(num + 1);
		}
		if (base.Id == HashTagsFieldGuid)
		{
			textField = HashTagsHTFieldId;
		}
		else if (textField == Guid.Empty)
		{
			textField = Guid.NewGuid();
		}
		string displayName;
		string text;
		if (IsKeyword)
		{
			displayName = "TaxKeywordTaxHTField";
			text = "TaxKeywordTaxHTField";
		}
		else
		{
			displayName = base.Title + "_" + num.ToString(CultureInfo.InvariantCulture);
			text = base.Id.ToString("N");
			if (text[0] >= '0' && text[0] <= '9')
			{
				Regex regex = new Regex(text[0].ToString());
				text = regex.Replace(text, ((char)checked((ushort)(text[0] + 55))).ToString(), 1);
			}
		}
		return fields.AddFieldAsXml(TaxonomyFeatureReceiver.BuildFieldSchema(SPFieldType.Note.ToString(), displayName, text, string.Empty, string.Empty, string.Empty, textField.ToString("B"), string.Empty, showInViewForms: false, hidden: true, canToggleHidden: true, demoteValueIntoStream: false, bDefaultListField: false), addToDefaultView: false, SPAddFieldOptions.AddToAllContentTypes | SPAddFieldOptions.AddFieldInternalNameHint);
	}

	/// <param name="op"></param>
	public override void OnAdded(SPAddFieldOptions op)
	{
		base.OnAdded(op);
		if (Fields == null || Fields.Web == null)
		{
			return;
		}
		try
		{
			if (Fields.Web.AvailableFields[base.Id] is TaxonomyField taxonomyField)
			{
				if (base.ParentList != null)
				{
					try
					{
						_ = base.ParentList.Fields[taxonomyField.textField];
					}
					catch (ArgumentException)
					{
						SPField sPField = Fields.Web.AvailableFields[taxonomyField.TextField];
						base.ParentList.Fields.AddFieldAsXml(sPField.SchemaXml, addToDefaultView: false, SPAddFieldOptions.AddToAllContentTypes | SPAddFieldOptions.AddFieldInternalNameHint);
					}
				}
				else if (!IsKeyword)
				{
					if (textField == Guid.Empty)
					{
						AddHiddenTextField(Fields);
					}
					else
					{
						try
						{
							_ = Fields.Web.AvailableFields[taxonomyField.textField];
						}
						catch (ArgumentException)
						{
							AddHiddenTextField(Fields);
						}
					}
				}
			}
		}
		catch (ArgumentException)
		{
		}
		if (base.ParentList != null)
		{
			ULS.SendTraceTag(846231864u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Adding hidden text field and event receivers to list");
			try
			{
				_ = base.ParentList.Fields[TextField];
			}
			catch (ArgumentException)
			{
				AddHiddenTextField(base.ParentList.Fields);
			}
			try
			{
				_ = base.ParentList.Fields[new Guid("{F3B0ADF9-C1A2-4b02-920D-943FBA4B3611}")];
			}
			catch (ArgumentException)
			{
				try
				{
					SPField sPField2 = base.ParentList.ParentWeb.AvailableFields[new Guid("{F3B0ADF9-C1A2-4b02-920D-943FBA4B3611}")];
					base.ParentList.Fields.AddFieldAsXml(sPField2.SchemaXml, addToDefaultView: false, SPAddFieldOptions.AddToAllContentTypes | SPAddFieldOptions.AddFieldInternalNameHint);
				}
				catch (ArgumentException)
				{
					ULS.SendTraceTag(943027048u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Taxonomy Catch All Field did not exist in the site columns");
				}
			}
			Assembly executingAssembly = Assembly.GetExecutingAssembly();
			string fullName = executingAssembly.FullName;
			AddEventReceiverIfNotExists(base.ParentList.EventReceivers, SPEventReceiverType.ItemAdding, fullName, "Microsoft.SharePoint.Taxonomy.TaxonomyItemEventReceiver", "TaxonomyItemSynchronousAddedEventReceiver", SPEventReceiverSynchronization.Synchronous);
			AddEventReceiverIfNotExists(base.ParentList.EventReceivers, SPEventReceiverType.ItemUpdating, fullName, "Microsoft.SharePoint.Taxonomy.TaxonomyItemEventReceiver", "TaxonomyItemUpdatingEventReceiver", SPEventReceiverSynchronization.Synchronous);
			base.ParentList.Update();
		}
		lock (NewFieldPropertyAccesor)
		{
			if (NewFieldPropertyAccesor.ContainsKey(ConnectionId) && NewFieldPropertyAccesor[ConnectionId].ContainsKey(base.Title))
			{
				ULS.SendTraceTag(829978490u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Updating custom properties of TaxonomyField");
				UpdateFromDictionary(NewFieldPropertyAccesor[ConnectionId][base.Title]);
				Update();
				if (NewFieldPropertyAccesor[ConnectionId].Count == 1)
				{
					NewFieldPropertyAccesor.Remove(ConnectionId);
				}
				else
				{
					NewFieldPropertyAccesor[ConnectionId].Remove(base.Title);
				}
			}
			else
			{
				ULS.SendTraceTag(829978672u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Saving hidden text field name");
				Update();
			}
		}
	}

	internal static void AddEventReceiverIfNotExists(SPEventReceiverDefinitionCollection eventReceiverCollection, SPEventReceiverType type, string assembly, string className, string receiverName, SPEventReceiverSynchronization synchronization)
	{
		if (eventReceiverCollection == null)
		{
			throw new ArgumentNullException("eventReceiverCollection");
		}
		if (string.IsNullOrEmpty(assembly))
		{
			throw new ArgumentNullException("Valid assembly name required");
		}
		foreach (SPEventReceiverDefinition item in eventReceiverCollection)
		{
			if (item.Assembly == assembly && className == item.Class && type == item.Type && item.Synchronization == synchronization)
			{
				return;
			}
		}
		SPEventReceiverDefinition sPEventReceiverDefinition2 = eventReceiverCollection.Add();
		sPEventReceiverDefinition2.Name = receiverName;
		sPEventReceiverDefinition2.Type = type;
		sPEventReceiverDefinition2.Assembly = assembly;
		sPEventReceiverDefinition2.Class = className;
		sPEventReceiverDefinition2.Synchronization = synchronization;
		sPEventReceiverDefinition2.Update();
	}

	public override void OnDeleting()
	{
		base.OnDeleting();
		if (base.ParentList == null)
		{
			return;
		}
		try
		{
			SPField sPField = Fields[TextField];
			sPField.Hidden = false;
			sPField.Update();
			sPField.Delete();
		}
		catch (ArgumentException)
		{
		}
		bool flag = false;
		foreach (SPField field in Fields)
		{
			if (field is TaxonomyField && field.InternalName != base.InternalName)
			{
				flag = true;
				break;
			}
		}
		if (!flag)
		{
			Assembly executingAssembly = Assembly.GetExecutingAssembly();
			List<SPEventReceiverDefinition> list = new List<SPEventReceiverDefinition>();
			foreach (SPEventReceiverDefinition eventReceiver in base.ParentList.EventReceivers)
			{
				if (eventReceiver.Assembly == executingAssembly.FullName && eventReceiver.Class == "Microsoft.SharePoint.Taxonomy.TaxonomyItemEventReceiver")
				{
					list.Add(eventReceiver);
				}
			}
			while (list.Count > 0)
			{
				list[0].Delete();
				list.RemoveAt(0);
			}
		}
		if (!IsKeyword)
		{
			return;
		}
		try
		{
			SPField fieldByInternalName = base.ParentList.Fields.GetFieldByInternalName("Keywords");
			if (fieldByInternalName != null && fieldByInternalName.CanToggleHidden)
			{
				fieldByInternalName.Hidden = false;
				fieldByInternalName.Update();
			}
		}
		catch (ArgumentException)
		{
		}
	}

	public override Dictionary<string, object> GetJsonClientFormFieldSchema(SPControlMode mode)
	{
		if (fieldSchema == null)
		{
			fieldSchema = base.GetJsonClientFormFieldSchema(mode);
			fieldSchema["SspId"] = SspId;
			fieldSchema["TermSetId"] = TermSetId;
			fieldSchema["AnchorId"] = AnchorId;
			fieldSchema["AllowFillIn"] = Open;
			fieldSchema["WidthCSS"] = "ms-long";
			fieldSchema["Lcid"] = CultureInfo.CurrentUICulture.LCID;
			fieldSchema["IsSpanTermSets"] = IsKeyword;
			fieldSchema["IsSpanTermStores"] = IsKeyword;
			fieldSchema["IsAddTerms"] = Open && (IsKeyword || CreateValuesInEditForm);
			fieldSchema["IsUseCommaAsDelimiter"] = true;
			fieldSchema["Disable"] = !IsTermSetValid || !IsAnchorValid;
			fieldSchema["WebServiceUrl"] = TaxonomyInternalService.GetWebServiceUrl(Web).AbsoluteUri;
		}
		return fieldSchema;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="value"></param>
	protected override bool HasValue(object value)
	{
		bool result = false;
		if (value != DBNull.Value && value != null)
		{
			if (AllowMultipleValues)
			{
				if (value is TaxonomyFieldValueCollection { Count: >0 })
				{
					result = true;
				}
			}
			else
			{
				result = true;
			}
		}
		return result;
	}

	internal int AddInvalidTermToHiddenList(TaxonomyFieldValue value)
	{
		int returnValue = -1;
		if (value != null)
		{
			CommonValidator.ValidateName(value.Label, "value");
			Guid termSetId;
			Guid termStoreId;
			if (IsKeyword)
			{
				termSetId = Guid.Empty;
				termStoreId = Guid.Empty;
			}
			else
			{
				termSetId = TermSetId;
				termStoreId = SspId;
			}
			SPUtility.ValidateFormDigest();
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite site = new SPSite(Fields.Web.Site.ID);
				SPList sPList = GetLookupList(site);
				if (sPList != null)
				{
					if (ContentIterator.UseLargeListQuerySemantics(sPList))
					{
						SPQuery query = BuildQueryForTerm(new Guid(value.TermGuid), 0, useIndex: true);
						ContentIterator ci = new ContentIterator();
						ci.ProcessListItems(sPList, query, delegate(SPListItem item)
						{
							Guid guid = new Guid(item["IdForTermSet"].ToString());
							if (guid == termSetId)
							{
								object obj = item["Term"];
								string text = ((obj == null) ? string.Empty : obj.ToString());
								if (text.Equals(value.Label, StringComparison.OrdinalIgnoreCase))
								{
									returnValue = item.ID;
									ci.Cancel = true;
								}
							}
						}, null);
					}
					else
					{
						SPQuery sPQuery = new SPQuery();
						StringBuilder stringBuilder = new StringBuilder("<View Scope=\"RecursiveAll\"><Query><Where>");
						stringBuilder.Append("<And><And><Eq><FieldRef Name=\"");
						stringBuilder.Append("IdForTerm");
						stringBuilder.Append("\"></FieldRef><Value Type=\"Text\">");
						stringBuilder.Append(value.TermGuid);
						stringBuilder.Append("</Value></Eq><Eq><FieldRef Name=\"");
						stringBuilder.Append("IdForTermSet");
						stringBuilder.Append("\"></FieldRef><Value Type=\"Text\">");
						stringBuilder.Append(termSetId);
						stringBuilder.Append("</Value></Eq></And><Eq><FieldRef Name=\"");
						stringBuilder.Append("Term");
						stringBuilder.Append("\"></FieldRef><Value Type=\"Text\">");
						stringBuilder.Append(value.Label);
						stringBuilder.Append("</Value></Eq></And></Where>");
						stringBuilder.Append(ContentIterator.ItemEnumerationOrderByID);
						stringBuilder.Append("</Query></View>");
						sPQuery.ViewXml = stringBuilder.ToString();
						sPQuery.RowLimit = 1u;
						SPListItemCollection items = sPList.GetItems(sPQuery);
						if (items.Count > 0)
						{
							returnValue = items[0].ID;
						}
					}
					if (returnValue < 0)
					{
						bool contentTypeSetInQueryString = false;
						bool flag = false;
						if (SPContext.Current != null)
						{
							contentTypeSetInQueryString = SPContext.Current.ContentTypeSetInQueryString;
							SPContext.Current.ContentTypeSetInQueryString = false;
							flag = true;
						}
						try
						{
							SPListItem sPListItem = sPList.AddItem();
							sPListItem["IdForTerm"] = value.TermGuid;
							sPListItem["IdForTermSet"] = termSetId;
							sPListItem["IdForTermStore"] = termStoreId;
							sPListItem["CatchAllData"] = "UNVALIDATED";
							sPListItem["Term"] = value.Label;
							sPListItem["Path"] = value.Label;
							foreach (SPField field in sPList.Fields)
							{
								if (field.Title.StartsWith("Term", StringComparison.Ordinal))
								{
									sPListItem[field.Title] = value.Label;
								}
								else if (field.Title.StartsWith("Path", StringComparison.Ordinal))
								{
									sPListItem[field.Title] = value.Label;
								}
							}
							sPListItem.Update();
							returnValue = sPListItem.ID;
							if (sPListItem.FileSystemObjectType == SPFileSystemObjectType.Folder)
							{
								throw new InvalidOperationException();
							}
							returnValue = sPListItem.ID;
							return;
						}
						finally
						{
							if (flag)
							{
								SPContext.Current.ContentTypeSetInQueryString = contentTypeSetInQueryString;
							}
						}
					}
				}
			});
			return returnValue;
		}
		throw new ArgumentException();
	}

	internal void UpdateFromDictionary(Dictionary<string, string> values)
	{
		if (values.ContainsKey("SspId"))
		{
			sspId = new Guid(values["SspId"]);
		}
		if (values.ContainsKey("TermSetId"))
		{
			termSetId = new Guid(values["TermSetId"]);
		}
		if (values.ContainsKey("AnchorId"))
		{
			anchorId = new Guid(values["AnchorId"]);
		}
		if (values.ContainsKey("UserCreated"))
		{
			userCreated = bool.Parse(values["UserCreated"]);
		}
		if (values.ContainsKey("Open"))
		{
			open = bool.Parse(values["Open"]);
		}
		if (values.ContainsKey("IsPathRendered"))
		{
			isPathRendered = bool.Parse(values["IsPathRendered"]);
		}
		if (values.ContainsKey("TargetTemplate"))
		{
			targetTemplate = values["TargetTemplate"];
		}
		if (values.ContainsKey("CreateValuesInEditForm"))
		{
			createValuesInEditForm = bool.Parse(values["CreateValuesInEditForm"]);
		}
		if (values.ContainsKey("IsKeyword"))
		{
			isKeyword = bool.Parse(values["IsKeyword"]);
		}
	}

	internal void SaveNewFieldProperty(string name, string value)
	{
		int connectionId = ConnectionId;
		Dictionary<string, Dictionary<string, string>> dictionary = null;
		lock (NewFieldPropertyAccesor)
		{
			if (!NewFieldPropertyAccesor.ContainsKey(connectionId))
			{
				NewFieldPropertyAccesor.Add(connectionId, new Dictionary<string, Dictionary<string, string>>());
			}
			dictionary = NewFieldPropertyAccesor[connectionId];
		}
		string title = base.Title;
		if (!(name == "SspId") && name == "TermSetId")
		{
			try
			{
				if (!ValidateTermSetId(new Guid(value)))
				{
					if (dictionary.ContainsKey(title))
					{
						dictionary[title].Clear();
					}
					ULS.SendTraceTag(829978674u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Tried to save an invalid term set id: {0}", value);
					throw new ArgumentOutOfRangeException();
				}
			}
			catch (FormatException innerException)
			{
				if (dictionary.ContainsKey(title))
				{
					dictionary[title].Clear();
				}
				ULS.SendTraceTag(829978675u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Tried to save an invalid term set id");
				throw new FormatException(Resources.GetString("ValueNotAGuid"), innerException);
			}
		}
		if (!dictionary.ContainsKey(title))
		{
			dictionary.Add(title, new Dictionary<string, string>());
		}
		if (dictionary[title].ContainsKey(name))
		{
			dictionary[title][name] = value;
		}
		else
		{
			dictionary[title].Add(name, value);
		}
	}

	private void Initialize(SPFieldCollection fields)
	{
		fieldsCollection = fields;
		SetProperties();
		if (base.LookupList != null)
		{
			return;
		}
		if (fields == null)
		{
			ULS.SendTraceTag(829978676u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Field collection was null when creating a taxonomy field");
			throw new ArgumentNullException(Resources.GetString("FieldsObjectNull"));
		}
		if (fields.Web == null || fields.Web.Site == null || fields.Web.Site.RootWeb == null)
		{
			ULS.SendTraceTag(829978677u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Root web of fields collection could not be retrieved");
			throw new ArgumentNullException(Resources.GetString("FieldsObjectNull"));
		}
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(fields.Web.Site.ID);
			base.LookupList = GetLookupListId(sPSite).ToString("B");
			base.LookupWebId = sPSite.RootWeb.ID;
		});
		base.LookupField = "Term$Resources:core,Language;";
	}

	internal static int GetEffectiveLcid(int lcid, TermStore termStore)
	{
		int result = lcid;
		if (lcid == -1 && termStore != null)
		{
			result = termStore.DefaultLanguage;
		}
		else if (lcid == -2 && termStore != null)
		{
			result = termStore.WorkingLanguage;
		}
		else if (!termStore.Languages.Contains(lcid))
		{
			result = termStore.DefaultLanguage;
		}
		return result;
	}

	private bool ValidateTermSetId(Guid id)
	{
		TermSet termSet = null;
		try
		{
			TaxonomySession taxonomySession = new TaxonomySession(Site);
			if (IsKeyword)
			{
				if (taxonomySession.TermStores.Count > 0)
				{
					return true;
				}
				return false;
			}
			TermStore termStore = taxonomySession.TermStores[SspId];
			if (termStore != null)
			{
				termSet = termStore.GetTermSet(id);
				if (termSet != null && !termSet.IsAvailableForTagging)
				{
					termSet = null;
				}
			}
		}
		catch (ArgumentOutOfRangeException)
		{
			ULS.SendTraceTag(1647801717u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Term store not found while validating termset Id");
		}
		return termSet != null;
	}

	private string ValidMultiTaxonomyFieldValue(TaxonomyFieldValueCollection taxFieldCollection)
	{
		StringBuilder stringBuilder = new StringBuilder();
		bool flag = true;
		foreach (TaxonomyFieldValue item in taxFieldCollection)
		{
			if (flag)
			{
				flag = false;
			}
			else
			{
				stringBuilder.Append(SPFieldMultiChoiceValue.Delimiter);
			}
			stringBuilder.Append(ValidTaxonomyFieldValue(item));
		}
		return stringBuilder.ToString();
	}

	internal string ValidTaxonomyFieldValue(TaxonomyFieldValue taxFieldValue)
	{
		taxFieldValue = ValidateTaxonomyFieldValue(taxFieldValue);
		if (taxFieldValue != null)
		{
			return taxFieldValue.WssId.ToString(CultureInfo.InvariantCulture) + SPFieldMultiColumnValue.Delimiter + taxFieldValue.ToString();
		}
		return string.Empty;
	}

	private static Guid ParseGuidFromCustomProperty(object obj)
	{
		if (obj == null)
		{
			return Guid.Empty;
		}
		if (obj is Guid)
		{
			return (Guid)obj;
		}
		return new Guid((string)obj);
	}

	private void SetProperties()
	{
		object customProperty = GetCustomProperty("SspId");
		if (customProperty != null)
		{
			SspId = ParseGuidFromCustomProperty(customProperty);
		}
		customProperty = GetCustomProperty("TermSetId");
		if (customProperty != null)
		{
			Guid guid = ParseGuidFromCustomProperty(customProperty);
			if (guid != Guid.Empty)
			{
				try
				{
					TermSetId = guid;
				}
				catch (ArgumentOutOfRangeException)
				{
					ULS.SendTraceTag(829978722u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Could not create the taxonomy field.  Field name is {0}, URL is {1}", base.Title, (fieldsCollection.List != null) ? fieldsCollection.List.DefaultViewUrl : "unknown list");
				}
			}
		}
		customProperty = GetCustomProperty("IsKeyword");
		if (customProperty != null)
		{
			IsKeyword = (bool)customProperty;
		}
		customProperty = GetCustomProperty("AnchorId");
		if (customProperty != null)
		{
			AnchorId = ParseGuidFromCustomProperty(customProperty);
		}
		customProperty = GetCustomProperty("UserCreated");
		if (customProperty != null)
		{
			UserCreated = (bool)customProperty;
		}
		customProperty = GetCustomProperty("Open");
		if (customProperty != null)
		{
			Open = (bool)customProperty;
		}
		customProperty = GetCustomProperty("TextField");
		if (customProperty != null)
		{
			try
			{
				TextField = new Guid((string)customProperty);
			}
			catch (FormatException)
			{
				if (base.Id == HashTagsFieldGuid)
				{
					textField = HashTagsHTFieldId;
				}
				else
				{
					textField = Guid.Empty;
				}
			}
		}
		customProperty = GetCustomProperty("IsPathRendered");
		if (customProperty != null)
		{
			IsPathRendered = (bool)customProperty;
		}
		customProperty = GetCustomProperty("TargetTemplate");
		if (customProperty != null)
		{
			TargetTemplate = (string)customProperty;
		}
		customProperty = GetCustomProperty("CreateValuesInEditForm");
		if (customProperty != null)
		{
			CreateValuesInEditForm = (bool)customProperty;
		}
		else
		{
			CreateValuesInEditForm = false;
		}
	}

	public static int[] GetWssIdsOfKeywordTerm(SPSite site, Guid termId, int limit)
	{
		return GetWssIdsOfTerm(site, Guid.Empty, Guid.Empty, termId, includeDescendants: false, limit);
	}

	public static int[] GetWssIdsOfTerm(SPSite site, Guid termStoreId, Guid termSetId, Guid termId, bool includeDescendants, int limit)
	{
		if (termSetId == Guid.Empty && includeDescendants)
		{
			throw new ArgumentException("Cannont include descendants on keyword searches");
		}
		List<int> children = new List<int>();
		if (limit > 0 && site != null)
		{
			TaxonomySession taxonomySession = new TaxonomySession(site);
			TermStore termStore = null;
			if (termSetId == Guid.Empty)
			{
				Term term = taxonomySession.GetTerm(termId);
				if (term != null)
				{
					termStore = term.TermStore;
				}
			}
			else
			{
				try
				{
					termStore = taxonomySession.TermStores[termStoreId];
				}
				catch (ArgumentException)
				{
				}
			}
			if (termStore != null)
			{
				List<int> itemIds;
				if (includeDescendants)
				{
					if (!termStore.Cache.WssIdCache.TryGetTermAndChildrenWssIds(site.ID, termSetId, termId, limit, out children))
					{
						termStore.Cache.WssIdCache.LoadChildren(site, termStore, termSetId, elevateIfNecessary: true);
						if (!termStore.Cache.WssIdCache.TryGetTermAndChildrenWssIds(site.ID, termSetId, termId, limit, out children))
						{
							ULS.SendTraceTag(1647801718u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "The cache did not load properly and children could not be found");
						}
					}
				}
				else if (TryGetWssIdsOfTerm(site, termStore, termSetId, termId, limit, out itemIds))
				{
					if (itemIds.Count > limit)
					{
						children.AddRange(itemIds);
						children.RemoveRange(limit, checked(children.Count - limit));
					}
					else
					{
						children = itemIds;
					}
				}
			}
		}
		return children.ToArray();
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public static string FilteringJavascript()
	{
		if (SPContext.Current.Site.CompatibilityLevel > 14)
		{
			return "var listId;\r\n            var fieldId;\r\n            var currentFilteredId;\r\n            var webServiceUrl;\r\n            var currentFilterMenu;\r\n            var isIncludeDescendants;\r\n\r\n            function RemoveGroupStringAndIsGroupRender(strUrl)\r\n            {\r\n                var groupString = /GroupString=[^&]*/gi;\r\n                strUrl = strUrl.replace(groupString, '');\r\n                var groupRender = /&IsGroupRender=TRUE/gi;\r\n                strUrl = strUrl.replace(groupRender, '');\r\n                return strUrl;\r\n            }\r\n\r\n            function GetFilterString(view, fieldName, key, termId, localIncludeDescendants)\r\n            {\r\n                var strUrl = window.parent.DeferCall('GetSource2', null, window.parent.ctxFilter != null ? window.parent.ctxFilter.clvp : null, true);\r\n                if (strUrl == null)\r\n                    strUrl = window.parent.window.location.href;\r\n                var strDocUrl = CanonicalizeUrlEncodingCase(strUrl);\r\n                var uri = new URI(strDocUrl, {disableEncodingDecodingForLegacyCode: true});\r\n                strDocUrl = '?' + uri.getQuery();\r\n\r\n                // Remove GroupString and IsGroupRender arguments\r\n                // These two arguments are not meant to be query string values for the filter dropdown\r\n                strDocUrl = RemoveGroupStringAndIsGroupRender(strDocUrl);\r\n\r\n                // remove the paged part if any\r\n                strDocUrl = RemoveOnlyPagingArgs(strDocUrl);\r\n\r\n                viewGuid=window.parent.GetUrlKeyValue('View', true);\r\n                if (viewGuid=='')\r\n                {\r\n                    strDocUrl=window.parent.StURLSetVar2(strDocUrl, 'View', view);\r\n                    viewGuid=view;\r\n                }\r\n                if (view.toLowerCase() !=viewGuid.toLowerCase())\r\n                {\r\n                    var encodedView=escapeProperly(view);\r\n                    if (encodedView.toLowerCase() !=viewGuid.toLowerCase())\r\n                    {\r\n                        var pattern=/\\?[^?]*/i;\r\n                        var idxQuery=strDocUrl.indexOf('?');\r\n                        if (idxQuery !=-1)\r\n                            strDocUrl=strDocUrl.replace(pattern,'?View='+view);\r\n                        else\r\n                            strDocUrl=strDocUrl+'?View='+view;\r\n                    }\r\n                }\r\n                var arrayField=strDocUrl.match('FilterFields?([0-9]+)='+fieldName+'&');\r\n                if (!arrayField)\r\n                {\r\n                    var idxQuery=strDocUrl.indexOf('?');\r\n                    if (idxQuery !=-1)\r\n                        strDocUrl=strDocUrl+'&';\r\n                    else\r\n                        strDocUrl=strDocUrl+'?';\r\n                    i=0;\r\n                    do\r\n                    {\r\n                        i++;\r\n                        FilterArray=strDocUrl.match('FilterFields?'+i+'=[^&]*');\r\n                    } while (FilterArray);\r\n                    var filterDataRegEx = new RegExp('FilterData'+i+'=[^&]*[&]*','g');\r\n                    strDocUrl = strDocUrl.replace(filterDataRegEx,'');\r\n                    if (!localIncludeDescendants)\r\n                    {\r\n                        strDocUrl=strDocUrl+'FilterField'+i+'='+fieldName+'&FilterValue'+i+'='+escapeProperly(key)+'&FilterOp'+i+'=In&FilterLookupId'+i+'=1&FilterData'+i+'=0%2C'+escapeProperly(termId);\r\n                    }\r\n                    else\r\n                    {\r\n                        strDocUrl=strDocUrl+'FilterField'+i+'='+fieldName+'&FilterValue'+i+'='+escapeProperly(key)+'&FilterOp'+i+'=In&FilterLookupId'+i+'=1&FilterData'+i+'=1%2C'+escapeProperly(termId);\r\n                    }\r\n                    strDocUrl=strDocUrl.replace('Filter=1&', '');\r\n                }\r\n                else\r\n                {\r\n                    filterNo=parseInt(arrayField[1]);\r\n                    var arrayValue=strDocUrl.match('FilterValue'+filterNo+'=[^&]*');\r\n                    if (arrayValue)\r\n                    {\r\n                        if (!localIncludeDescendants)\r\n                            strDocUrl=strDocUrl.replace(arrayValue[0], 'FilterValue'+filterNo+'='+escapeProperly(key));\r\n                        else\r\n                            strDocUrl=strDocUrl.replace(arrayValue[0], 'FilterValue'+filterNo+'='+escapeProperly(key));\r\n                    }\r\n                    else\r\n                    {\r\n                        if (!localIncludeDescendants)\r\n                            strDocUrl = strDocUrl + '&FilterValue'+filterNo+'='+escapeProperly(key);\r\n                        else\r\n                            strDocUrl = strDocUrl + '&FilterValue'+filterNo+'='+escapeProperly(key);\r\n                    }\r\n\r\n                    var arrayValue=strDocUrl.match('FilterOp'+filterNo+'=[^&]*');\r\n                    if (arrayValue)\r\n                    {\r\n                        strDocUrl=strDocUrl.replace(arrayValue[0], 'FilterOp'+filterNo+'=In');\r\n                    }\r\n                    else\r\n                    {\r\n                        strDocUrl = strDocUrl + '&FilterOp'+filterNo+'=In';\r\n                    }\r\n\r\n                    var arrayValue=strDocUrl.match('FilterLookupId'+filterNo+'=[^&]*');\r\n                    if (arrayValue)\r\n                    {\r\n                        strDocUrl=strDocUrl.replace(arrayValue[0], 'FilterLookupId'+filterNo+'=1');\r\n                    }\r\n                    else\r\n                    {\r\n                        strDocUrl = strDocUrl + '&FilterLookupId'+filterNo+'=1';\r\n                    }\r\n\r\n                    var arrayValue=strDocUrl.match('FilterData'+filterNo+'=[^&#]*');\r\n                    if (arrayValue)\r\n                    {\r\n                        if (!localIncludeDescendants)\r\n                            strDocUrl=strDocUrl.replace(arrayValue[0], 'FilterData'+filterNo+'=0%2C'+escapeProperly(termId));\r\n                        else\r\n                            strDocUrl=strDocUrl.replace(arrayValue[0], 'FilterData'+filterNo+'=1%2C'+escapeProperly(termId));\r\n                    }\r\n                    else\r\n                    {\r\n                        if (!localIncludeDescendants)\r\n                            strDocUrl = strDocUrl + 'FilterData'+filterNo+'=0%2C'+escapeProperly(termId);\r\n                        else\r\n                            strDocUrl = strDocUrl + 'FilterData'+filterNo+'=1%2C'+escapeProperly(termId);\r\n                    }\r\n\r\n                    strDocUrl=strDocUrl.replace('Filter=1&', '');\r\n                }\r\n                arrayField=strDocUrl.match('FilterField([0-9]+)=');\r\n                if (!arrayField)\r\n                    strDocUrl=strDocUrl+'&FilterClear=1';\r\n                else\r\n                    strDocUrl=strDocUrl.replace('&FilterClear=1', '');\r\n\r\n                uri.setQuery(strDocUrl);\r\n                strDocUrl = uri.getString();\r\n\r\n                var ich = strDocUrl.indexOf('?');\r\n                ich = strDocUrl.substr(ich + 1).indexOf('?');\r\n                if (ich >= 0)\r\n                    debugger;\r\n                return strDocUrl;\r\n            }\r\n\r\n            function SelectAndEngage(index)\r\n            {\r\n                for (i = 0 ; i < index ; i++)\r\n                {\r\n                    window.parent.MoveMenuSelection(currentFilterMenu, 1);\r\n                }\r\n                window.parent.EngageSelection(currentFilterMenu, false, false, true);\r\n            }\r\n\r\n            function ToggleVisibility(id)\r\n            {\r\n                // First find the node that was clicked\r\n                // then on the children (there deeper then parent, ie string is longer)\r\n                // open if it's parent is open\r\n                var found = false;\r\n                var opening;\r\n                var baseLength;\r\n                var currLength;\r\n                var currChange = true;\r\n                var currentHierarchy;\r\n                var currentLength;\r\n                for (var i=0;i<currentFilterMenu.childNodes.length;i++)\r\n                {\r\n                    if (found)\r\n                    {\r\n                        currentHierarchy = currentFilterMenu.childNodes[i].getAttribute('hierarchy');\r\n                        if (opening)\r\n                        {\r\n                            currentLength = currentHierarchy.length;\r\n                            if (currentLength > baseLength)\r\n                            {\r\n                                if (currChange)\r\n                                {\r\n                                    // Make it visible\r\n                                    currentFilterMenu.childNodes[i].style.display = '';\r\n                                    // if plus, set currChange false, set currLength to length\r\n                                    if (currentHierarchy.indexOf('+') != -1)\r\n                                    {\r\n                                        currChange = false;\r\n                                        currLength = currentLength;\r\n                                    }\r\n                                    // else continue\r\n                                }\r\n                                else if (currentLength <= currLength)\r\n                                {\r\n                                    // Make it visible\r\n                                    currentFilterMenu.childNodes[i].style.display = '';\r\n                                    // if plus, set currChange false, set currLength to length\r\n                                    if (currentHierarchy.indexOf('+') != -1)\r\n                                    {\r\n                                        currChange= false;\r\n                                        currLength = currentLength;\r\n                                    }\r\n                                    // else set currChange to true\r\n                                    else\r\n                                    {\r\n                                        currChange = true;\r\n                                    }\r\n                                }\r\n                            }\r\n                            else\r\n                            {\r\n                                // Stop processing by setting found to false\r\n                                found = false;\r\n                            }\r\n                        }\r\n                        else\r\n                        {\r\n                            if (currentHierarchy.length > baseLength)\r\n                            {\r\n                                currentFilterMenu.childNodes[i].style.display = 'none';\r\n                            }\r\n                            else\r\n                            {\r\n                                found = false;\r\n                            }\r\n                        }\r\n                    }\r\n                    if (!found && currentFilterMenu.childNodes[i].id == id)\r\n                    {\r\n                        found = true;\r\n                        var spaces = currentFilterMenu.childNodes[i].getAttribute('spaces');\r\n                        var hierarchy = currentFilterMenu.childNodes[i].getAttribute('hierarchy');\r\n                        if (hierarchy.indexOf('+') != -1)\r\n                        {\r\n                            currentFilterMenu.childNodes[i].setAttribute('hierarchy', spaces + '- ');\r\n                            opening = true;\r\n                        }\r\n                        else\r\n                        {\r\n                            currentFilterMenu.childNodes[i].setAttribute('hierarchy', spaces + '+ ');\r\n                            opening = false;\r\n                        }\r\n                        baseLength = hierarchy.length;\r\n                    }\r\n                }\r\n                currentFilterMenu._onDestroy=null;\r\n                window.parent.OMenu(currentFilterMenu, window.parent.filterTable, true, null, -1);\r\n                currentFilterMenu._onDestroy=window.parent.OnMouseOutFilter;\r\n            }\r\n\r\n            function SetCallbackFunctions()\r\n            {\r\n                if (!(window.parent.onSuccessCallbackFunction))\r\n                {\r\n                    ExecuteScriptText(GetCallbackFunctionStrings());\r\n                }\r\n\r\n                if (!(window.parent.onSuccessCallbackFunction))\r\n                {\r\n                    alert('Script did not load in parent window');\r\n                }\r\n            }\r\n\r\n            function GetCallbackFunctionStrings()\r\n            {\r\n                return 'function onSuccessCallbackFunction(result, userContext)' +\r\n                   '{' +\r\n                        \"var level = userContext['level'];\" +\r\n                        \"var view = userContext['view'];\" +\r\n                        \"var id = userContext['id'];\" +\r\n                        \"var filterField = userContext['fieldName'];\" +\r\n                        \"var frameIndex = userContext['frameIndex'];\" +\r\n                        \"var paging = userContext['paging'];\" +\r\n                        \"var filterMenu = userContext['currentFilterMenu'];\" +\r\n                        'if (filterMenu != null)' +\r\n                        '{' +\r\n                            \"if (filterTable != null && filterTable.getAttribute('Name') != null)\" +\r\n                            '{' +\r\n                            \"    var iframe=document.getElementById('FilterIframe'+filterTable.getAttribute('CtxNum')); \" +\r\n                            '    if (iframe != null)' +\r\n                            '    {' +\r\n                            '        var iframeDoc=null;' +\r\n                            '        if (iframe.contentDocument)' +\r\n                            '        {' +\r\n                            '            iframeDoc=iframe.contentDocument;' +\r\n                            '        }' +\r\n                            '        else if (iframe.contentWindow && iframe.contentWindow.document)' +\r\n                            '        {' +\r\n                            '            iframeDoc=iframe.contentWindow.document;' +\r\n                            '        }' +\r\n                            '        else if (iframe.document)' +\r\n                            '        {' +\r\n                            '            iframeDoc=iframe.document;' +\r\n                            '        }' +\r\n                            '        var localPop;' +\r\n                            '        if (iframeDoc && iframeDoc.parentWindow && iframeDoc.parentWindow.PopulateFilterMenu)' +\r\n                                     '{' +\r\n                                        'localPop = iframeDoc.parentWindow.PopulateFilterMenu;' +\r\n                                     '}' +\r\n                                     'else if (iframeDoc && iframeDoc.defaultView && iframeDoc.defaultView.PopulateFilterMenu)' +\r\n                                     '{' +\r\n                                        'localPop = iframeDoc.defaultView.PopulateFilterMenu;' +\r\n                                     '}' +\r\n                            '        if (localPop)' +\r\n                            '        {' +\r\n                            \"          var receivedData = iframeDoc.createElement('SPAN'); \" +\r\n                            '           receivedData.innerHTML = result; ' +\r\n                            '           iframeDoc.body.appendChild(receivedData);' +\r\n                            '            receivedData = iframeDoc.body.lastChild.firstChild;' +\r\n                                        \"localPop(filterField, filterMenu, receivedData, frameIndex, view, level, '', paging == 'true'?'page' + id:id); \" +\r\n                                        'var menus;' +\r\n                                        \"if (paging == 'false')\" +\r\n                                        '{' +\r\n                                            'menus = document.getElementsByName(id);' +\r\n                                        '}' +\r\n                                        'else' +\r\n                                        '{' +\r\n                                            \"menus = document.getElementsByName('page' + id);\" +\r\n                                        '}' +\r\n                                        'if (menus != null)' +\r\n                                        '{' +\r\n                                            'for (var i = menus.length - 1; i >= 0 ; i--)' +\r\n                                            '{' +\r\n                                                'var menu = menus[i];' +\r\n                                                'if (menu != null)' +\r\n                                                '{' +\r\n                                                    \"if (paging == 'false')\" +\r\n                                                    '{' +\r\n                                                        \"   var spaces = menu.getAttribute('spaces');\" +\r\n                                                        \"   menu.removeAttribute('hierarchy');\" +\r\n                                                        \"   menu.setAttribute('hierarchy', spaces + '- ');\" +\r\n                                                    '}' +\r\n                                                    'else' +\r\n                                                    '{' +\r\n                                                        'menu.parentNode.removeChild(menu);' +\r\n                                                    '}' +\r\n                                                '}' +\r\n                                            '}' +\r\n                                        '}' +\r\n\"else alert('No values with: ' + id);\" +\r\n                            '           filterMenu._onDestroy= null;' +\r\n                            '           OMenu(filterMenu, filterTable, true, null, -1);' +\r\n                            '           filterMenu._onDestroy=OnMouseOutFilter;' +\r\n                           '        }' +\r\n\"else alert('no populate filter menu');\" +\r\n                            '    }' +\r\n\"else alert('no IFrame');\" +\r\n                            '}' +\r\n\"else alert('no filter table');\" +\r\n                        '}' +\r\n\"else alert('no filter menu');\" +\r\n                      '}' +\r\n                       'function onFailedCallbackFunction(result){alert(result);}';\r\n            }\r\n\r\n            function ExecuteScriptText(script)\r\n            {\r\n                    var elem = parent.window.document.createElement('SCRIPT');\r\n                    elem.setAttribute('type', 'text/javascript');\r\n                    if (parent.window.browseris.safari)\r\n                    {\r\n                        elem.innerHTML = script;\r\n                    }\r\n                    else\r\n                    {\r\n                        elem.text = script;\r\n                    }\r\n                    window.parent.document.body.appendChild(elem);\r\n            }\r\n\r\n            function PagingPopulateFilterMenu(filterField, id, level, frameIndex, view)\r\n            {\r\n                SetCallbackFunctions();\r\n\r\n                var context = {};\r\n                context['level'] = level;\r\n                context['view'] = view;\r\n                context['id'] = id;\r\n                context['fieldName'] = filterField;\r\n                context['frameIndex'] = frameIndex;\r\n                context['paging'] = 'true';\r\n                context['currentFilterMenu'] = currentFilterMenu;\r\n\r\n                var parameters = {};\r\n                parameters['listId'] = listId;\r\n                parameters['fieldId'] = fieldId;\r\n                parameters['termId'] = id;\r\n                parameters['currentFilteredId'] = currentFilteredId;\r\n                parameters['isIncludeDescendants'] = isIncludeDescendants;\r\n                window.parent.Sys.Net.WebServiceProxy.invoke(webServiceUrl, 'GetRestOfFilteringHierarchy', false, parameters, window.parent.Function.createDelegate(context, window.parent.onSuccessCallbackFunction), window.parent.Function.createDelegate(context, window.parent.onFailedCallbackFunction), context);\r\n            }\r\n\r\n            function DelayedPopulateFilterMenu(filterField, id, level, frameIndex, view)\r\n            {\r\n                var menus=window.parent.document.getElementsByName(id);\r\n                if (menus != null)\r\n                {\r\n                    for (var i = 0 ; i < menus.length; i++)\r\n                    {\r\n                        var menu = menus[i];\r\n                        if (menu != null)\r\n                        {\r\n                            menu.removeAttribute('onExpand');\r\n                            if (window.parent.document.parentWindow)\r\n                            {\r\n                                menu.setAttribute('onExpand', \"javascript:window.frames['\" + frameIndex + \"'].document.parentWindow.ToggleVisibility('\" + id + \"')\");\r\n                            }\r\n                            else\r\n                            {\r\n                                menu.setAttribute('onExpand', \"javascript:window.frames['\" + frameIndex + \"'].document.defaultView.ToggleVisibility('\" + id + \"')\");\r\n                            }\r\n                        }\r\n                    }\r\n                    SetCallbackFunctions();\r\n\r\n                    var context = {};\r\n                    context['level'] = level;\r\n                    context['view'] = view;\r\n                    context['id'] = id;\r\n                    context['fieldName'] = filterField;\r\n                    context['frameIndex'] = frameIndex;\r\n                    context['paging'] = 'false';\r\n                    context['currentFilterMenu'] = currentFilterMenu;\r\n\r\n                    var parameters = {};\r\n                    parameters['listId'] = listId;\r\n                    parameters['fieldId'] = fieldId;\r\n                    parameters['termId'] = id;\r\n                    parameters['currentFilteredId'] = currentFilteredId;\r\n                    parameters['isIncludeDescendants'] = isIncludeDescendants;\r\n                    window.parent.Sys.Net.WebServiceProxy.invoke(webServiceUrl, 'GetNextFilteringHierarchy', false, parameters, window.parent.Function.createDelegate(context, window.parent.onSuccessCallbackFunction), window.parent.Function.createDelegate(context, window.parent.onFailedCallbackFunction), context);\r\n\r\n                }\r\n                else\r\n                {\r\n                    alert('menu == null');\r\n                }\r\n            }\r\n\r\n            function InsertAfter(parentMenu, mi, insertAfter, previousTermsAdded)\r\n            {\r\n                if (insertAfter != null)\r\n                {\r\n                    var found = false;\r\n                    for (var i=0;i<parentMenu.childNodes.length;i++)\r\n                    {\r\n                        var id=parentMenu.childNodes[i].id;\r\n                        if (id == insertAfter && parentMenu.childNodes.length > (i + 1 + previousTermsAdded))\r\n                        {\r\n                            parentMenu.childNodes[i+1].parentNode.insertBefore(mi, parentMenu.childNodes[i+1+previousTermsAdded]);\r\n                            found = true;\r\n                            break;\r\n                        }\r\n                    }\r\n                    if (!found)\r\n                    {\r\n                        window.parent.AChld(parentMenu,mi);\r\n                    }\r\n                }\r\n                else\r\n                {\r\n                    window.parent.AChld(parentMenu, mi);\r\n                }\r\n            }\r\n\r\n            function PopulateFilterMenu(filterField, parentMenu, parentList, frameIndex, view, level, firstKey, insertAfter)\r\n            {\r\n                    var returnVal = '';\r\n\r\n                    var nodesInserted = 0;\r\n                    var currNode = parentList.firstChild;\r\n                    var newLevel = Number(level) + 1;\r\n                    while (currNode != null)\r\n                    {\r\n                        var key = currNode.innerHTML;\r\n                        if (key == '')\r\n                        {\r\n                            key = '0';\r\n                        }\r\n                        currNode = currNode.nextSibling;\r\n                        if (currNode != null)\r\n                        {\r\n                            var strMenuText = currNode.innerHTML;\r\n                            currNode = currNode.nextSibling;\r\n                            if (currNode != null)\r\n                            {\r\n                                var hasChildren = currNode.innerHTML;\r\n                                currNode = currNode.nextSibling;\r\n                                if (currNode != null)\r\n                                {\r\n                                    var highLight = currNode.innerHTML;\r\n                                    currNode = currNode.nextSibling;\r\n                                    if (currNode != null)\r\n                                    {\r\n                                        var termId = currNode.innerHTML;\r\n                                        currNode = currNode.nextSibling;\r\n\r\n                                        if (hasChildren)\r\n                                        {\r\n                                            var strFilterUrl=\"javascript:window.parent.HandleFilter(window.parent.event, '\"+ STSScriptEncode(GetFilterString(view, filterField, key, termId, isIncludeDescendants))+\"')\";\r\n                                            var mi = window.parent.CMOpt(strMenuText, strFilterUrl);\r\n                                            mi.id = termId;\r\n                                            mi.name = termId;\r\n                                            var spaces = '';\r\n                                            var j = 0;\r\n                                            for (j=1 ; j < level ; j++)\r\n                                            {\r\n                                                spaces = spaces + '&nbsp;';\r\n                                            }\r\n                                            mi.setAttribute('spaces', spaces);\r\n\r\n                                            var command;\r\n\r\n                                            if (window.parent.document.parentWindow)\r\n                                            {\r\n                                                command = \"javascript:window.frames['\" + frameIndex + \"'].document.parentWindow.DelayedPopulateFilterMenu('\" + filterField + \"','\" + termId + \"','\" + newLevel + \"','\" + frameIndex + \"','\" + view + \"', \" + isIncludeDescendants + \")\";\r\n                                            }\r\n                                            else\r\n                                            {\r\n                                                command = \"javascript:window.frames['\" + frameIndex + \"'].document.defaultView.DelayedPopulateFilterMenu('\" + filterField + \"','\" + termId + \"','\" + newLevel + \"','\" + frameIndex + \"','\" + view + \"', \" + isIncludeDescendants + \")\";\r\n                                            }\r\n                                            mi.setAttribute('name',termId);\r\n                                            mi.setAttribute('onExpand', command);\r\n                                            mi.setAttribute('hierarchy', spaces + '+ ');\r\n                                            InsertAfter(parentMenu, mi, insertAfter, nodesInserted++);\r\n                                        }\r\n                                        else\r\n                                        {\r\n                                            var strFilterUrl=\"javascript:window.parent.HandleFilter(window.parent.event, '\"+\tSTSScriptEncode(GetFilterString(view, filterField, key, termId, isIncludeDescendants))+\"')\";\r\n                                            var spaces = ' ';\r\n                                            var j = 0;\r\n                                            for (j=0 ; j < level ; j++)\r\n                                            {\r\n                                                spaces = spaces + '&nbsp;';\r\n                                            }\r\n                                            var mi=window.parent.CMOpt(strMenuText, strFilterUrl);\r\n                                            mi.setAttribute('spaces', spaces);\r\n                                            mi.setAttribute('hierarchy', spaces);\r\n                                            InsertAfter(parentMenu, mi, insertAfter, nodesInserted++);\r\n                                        }\r\n\r\n                                        if (highLight)\r\n                                        {\r\n                                            mi.setAttribute('checked', 'true');\r\n                                        }\r\n                                    }\r\n                                }\r\n                            }\r\n                        }\r\n                    }\r\n                    var paged = parentList.getAttribute('paging');\r\n                    var lastTermId = parentList.getAttribute('lastTermId');\r\n                    if (paged == 'true')\r\n                    {\r\n                        var mi = window.parent.CMOpt('', '');\r\n                        mi.id = 'page' + lastTermId;\r\n                        mi.name = 'page' + lastTermId;\r\n                        var spaces = '';\r\n                        var j = 0;\r\n                        for (j=1 ; j < level ; j++)\r\n                        {\r\n                            spaces = spaces + '&nbsp;';\r\n                        }\r\n                        if (window.parent.document.parentWindow)\r\n                        {\r\n                            command = \"javascript:window.frames['\" + frameIndex + \"'].document.parentWindow.PagingPopulateFilterMenu('\" + filterField + \"','\" + lastTermId + \"','\" + level + \"','\" + frameIndex + \"','\" + view + \"', \" + !isIncludeDescendants + \")\";\r\n                        }\r\n                        else\r\n                        {\r\n                            command = \"javascript:window.frames['\" + frameIndex + \"'].document.defaultView.PagingPopulateFilterMenu('\" + filterField + \"','\" + lastTermId + \"','\" + level + \"','\" + frameIndex + \"','\" + view + \"', \" + !isIncludeDescendants + \")\";\r\n                        }\r\n                        mi.setAttribute('name','page' + lastTermId);\r\n                        mi.setAttribute('onExpand', command);\r\n                        mi.setAttribute('spaces', spaces);\r\n                        mi.setAttribute('hierarchy', spaces + 'More');\r\n                        InsertAfter(parentMenu, mi, insertAfter, nodesInserted++);\r\n                    }\r\n\r\n                    return returnVal;\r\n            }\r\n\r\n            var includeMenu;\r\n\r\n            function InsertDescendantMenu(parentMenu, fieldName, view, descendantsKey)\r\n            {\r\n                var enabled = false;\r\n                isIncludeDescendants = false;\r\n                var text = '" + SPEncode.ScriptEncode(Resources.GetString("FilterMenueIncludeDescendants")) + "';\r\n                currentFilterMenu = window.parent.currentFilterMenu;\r\n\r\n                var strUrl = window.parent.DeferCall('GetSource2', null, window.parent.ctxFilter != null ? window.parent.ctxFilter.clvp : null, true);\r\n                if (strUrl == null)\r\n                    strUrl = window.parent.window.location.href;\r\n                var url = strUrl;\r\n                var arrayField = url.match('FilterField([0-9]+)='+fieldName);\r\n                if (arrayField !=null)\r\n                {\r\n                    var index = arrayField[1];\r\n                    enabled = true;\r\n                    arrayField = url.match('FilterData'+index+'=([^&#]*)');\r\n                    if (arrayField)\r\n                    {\r\n                        filterData = unescapeProperly(arrayField[1]);\r\n                        var firstComma = filterData.indexOf(',');\r\n                        var includeDescendants;\r\n                        var key;\r\n                        if (firstComma != -1)\r\n                        {\r\n                            includeDescendants = filterData.substr(0,firstComma);\r\n                            termId = filterData.substr(firstComma+1, filterData.length);\r\n                        }\r\n                        else\r\n                        {\r\n                            includeDescendants = filterData;\r\n                            filterData = '';\r\n                            key = '';\r\n                        }\r\n                        if (includeDescendants != null && includeDescendants == '1')\r\n                        {\r\n                            text = '" + SPEncode.ScriptEncode(Resources.GetString("FilterMenueExcludeDescendants")) + "';\r\n                            isIncludeDescendants = true;\r\n                        }\r\n                    }\r\n                }\r\n                includeMenu=window.parent.CAMOpt(parentMenu, text, \"javascript:alert('Menu not set');\", '" + CommonUtilities.LayoutsVersionUrl + "images/' + (isIncludeDescendants?'IncludeDescendantsSelected':'IncludeDescendants') + '.png');\r\n                if (enabled)\r\n                {\r\n                    var descendantUrl = GetFilterString(view, fieldName, descendantsKey, termId, !isIncludeDescendants);\r\n                    if (descendantUrl.length < 2048)\r\n                    {\r\n                        includeMenu.setAttribute('onMenuClick', \"javascript:window.parent.HandleFilter(window.parent.event, '\"+STSScriptEncode(descendantUrl)+\"')\");\r\n                    }\r\n                    else\r\n                    {\r\n                        enabled = false;\r\n                    }\r\n                }\r\n                includeMenu.setAttribute('enabled', enabled);\r\n            }\r\n\r\n            function GetFilterKey(fieldName)\r\n            {\r\n                var strUrl = window.parent.DeferCall('GetSource2', null, window.parent.ctxFilter != null ? window.parent.ctxFilter.clvp : null, true);\r\n                if (strUrl == null)\r\n                    strUrl = window.parent.window.location.href;\r\n                var url = strUrl;\r\n                var arrayField = url.match('FilterField([0-9]+)='+fieldName);\r\n                if (arrayField !=null)\r\n                {\r\n                    var index = arrayField[1];\r\n                    arrayField = url.match('FilterValue'+index+'=([^&]*)');\r\n                    if (arrayField != null)\r\n                    {\r\n                        var allKeys = unescapeProperly(arrayField[1]);\r\n                        if (allKeys != null)\r\n                        {\r\n                            var firstKey;\r\n                            var firstComma = allKeys.lastIndexOf(',');\r\n                            if (firstComma != -1)\r\n                            {\r\n                                firstKey = allKeys.substr(firstComma+1);\r\n                            }\r\n                            else\r\n                            {\r\n                                firstKey = allKeys;\r\n                            }\r\n                            return firstKey;\r\n                        }\r\n                    }\r\n                }\r\n\r\n                return '';\r\n            }\r\n\r\n            function CustomPopulateFilterMenu(parentMenu, parentList, frameIndex, view, fieldName)\r\n            {\r\n                parentMenu['hideMenu'] = true;\r\n                currentFilteredId = parentList.getAttribute('currentlyFilteredId');\r\n                isIncludeDescendants = parentList.getAttribute('isIncludeDescendants');\r\n                var escapedFieldName = escapeProperly(fieldName);\r\n                var descendantsKey = parentList.getAttribute('descendantsKey');\r\n                InsertDescendantMenu(parentMenu, escapedFieldName, view, descendantsKey);\r\n\r\n                var firstKey = GetFilterKey(escapedFieldName);\r\n                webServiceUrl = parentList.getAttribute('serviceUrl');\r\n                listId = parentList.getAttribute('listId');\r\n                fieldId = parentList.getAttribute('fieldId');\r\n                var filteredDescendants = PopulateFilterMenu(escapedFieldName, parentMenu, parentList, frameIndex, view, 1, firstKey);\r\n            }";
		}
		return "var listId;\r\n            var fieldId;\r\n            var currentFilteredId;\r\n            var webServiceUrl;\r\n            var currentFilterMenu;\r\n            var isIncludeDescendants;\r\n            function GetFilterString(view, fieldName, key, termId, localIncludeDescendants)\r\n            {\r\n                var strUrl = window.parent.DeferCall('GetSource2', null, window.parent.ctxFilter != null ? window.parent.ctxFilter.clvp : null);\r\n                if (strUrl == null)\r\n                    strUrl = window.parent.window.location.href;\r\n                var strDocUrl = CoreInvoke('CanonicalizeUrlEncodingCase',strUrl);\r\n                var curl = new CUrl(strDocUrl);\r\n                strDocUrl = curl.query;\r\n\r\n                // remove the paged part if any\r\n                strDocUrl = RemoveOnlyPagingArgs(strDocUrl);\r\n\r\n                viewGuid=window.parent.GetUrlKeyValue('View', true);\r\n                if (viewGuid=='')\r\n                {\r\n                    strDocUrl=window.parent.StURLSetVar2(strDocUrl, 'View', view);\r\n                    viewGuid=view;\r\n                }\r\n                if (view.toLowerCase() !=viewGuid.toLowerCase())\r\n                {\r\n                    var encodedView=escapeProperly(view);\r\n                    if (encodedView.toLowerCase() !=viewGuid.toLowerCase())\r\n                    {\r\n                        var pattern=/\\?[^?]*/i;\r\n                        var idxQuery=strDocUrl.indexOf('?');\r\n                        if (idxQuery !=-1)\r\n                            strDocUrl=strDocUrl.replace(pattern,'?View='+view);\r\n                        else\r\n                            strDocUrl=strDocUrl+'?View='+view;\r\n                    }\r\n                }\r\n                var arrayField=strDocUrl.match('FilterField([0-9]+)='+fieldName+'&');\r\n                if (!arrayField)\r\n                {\r\n                    var idxQuery=strDocUrl.indexOf('?');\r\n                    if (idxQuery !=-1)\r\n                        strDocUrl=strDocUrl+'&';\r\n                    else\r\n                        strDocUrl=strDocUrl+'?';\r\n                    i=0;\r\n                    do\r\n                    {\r\n                        i++;\r\n                        FilterArray=strDocUrl.match('FilterField'+i+'=[^&]*');\r\n                    } while (FilterArray);\r\n                    var filterDataRegEx = new RegExp('FilterData'+i+'=[^&]*[&]*','g');\r\n                    strDocUrl = strDocUrl.replace(filterDataRegEx,'');\r\n                    if (!localIncludeDescendants)\r\n                    {\r\n                        strDocUrl=strDocUrl+'FilterField'+i+'='+fieldName+'&FilterValue'+i+'='+escapeProperly(key)+'&FilterOp'+i+'=In&FilterLookupId'+i+'=1&FilterData'+i+'=0%2C'+escapeProperly(termId);\r\n                    }\r\n                    else\r\n                    {\r\n                        strDocUrl=strDocUrl+'FilterField'+i+'='+fieldName+'&FilterValue'+i+'='+escapeProperly(key)+'&FilterOp'+i+'=In&FilterLookupId'+i+'=1&FilterData'+i+'=1%2C'+escapeProperly(termId);\r\n                    }\r\n                    strDocUrl=strDocUrl.replace('Filter=1&', '');\r\n                }\r\n                else\r\n                {\r\n                    filterNo=parseInt(arrayField[1]);\r\n                    var arrayValue=strDocUrl.match('FilterValue'+filterNo+'=[^&]*');\r\n                    if (arrayValue)\r\n                    {\r\n                        if (!localIncludeDescendants)\r\n                            strDocUrl=strDocUrl.replace(arrayValue[0], 'FilterValue'+filterNo+'='+escapeProperly(key));\r\n                        else\r\n                            strDocUrl=strDocUrl.replace(arrayValue[0], 'FilterValue'+filterNo+'='+escapeProperly(key));\r\n                    }\r\n                    else\r\n                    {\r\n                        if (!localIncludeDescendants)\r\n                            strDocUrl = strDocUrl + '&FilterValue'+filterNo+'='+escapeProperly(key);\r\n                        else\r\n                            strDocUrl = strDocUrl + '&FilterValue'+filterNo+'='+escapeProperly(key);\r\n                    }\r\n\r\n                    var arrayValue=strDocUrl.match('FilterOp'+filterNo+'=[^&]*');\r\n                    if (arrayValue)\r\n                    {\r\n                        strDocUrl=strDocUrl.replace(arrayValue[0], 'FilterOp'+filterNo+'=In');\r\n                    }\r\n                    else\r\n                    {\r\n                        strDocUrl = strDocUrl + '&FilterOp'+filterNo+'=In';\r\n                    }\r\n\r\n                    var arrayValue=strDocUrl.match('FilterLookupId'+filterNo+'=[^&]*');\r\n                    if (arrayValue)\r\n                    {\r\n                        strDocUrl=strDocUrl.replace(arrayValue[0], 'FilterLookupId'+filterNo+'=1');\r\n                    }\r\n                    else\r\n                    {\r\n                        strDocUrl = strDocUrl + '&FilterLookupId'+filterNo+'=1';\r\n                    }\r\n\r\n                    var arrayValue=strDocUrl.match('FilterData'+filterNo+'=[^&]*');\r\n                    if (arrayValue)\r\n                    {\r\n                        if (!localIncludeDescendants)\r\n                            strDocUrl=strDocUrl.replace(arrayValue[0], 'FilterData'+filterNo+'=0%2C'+escapeProperly(termId));\r\n                        else\r\n                            strDocUrl=strDocUrl.replace(arrayValue[0], 'FilterData'+filterNo+'=1%2C'+escapeProperly(termId));\r\n                    }\r\n                    else\r\n                    {\r\n                        if (!localIncludeDescendants)\r\n                            strDocUrl = strDocUrl + 'FilterData'+filterNo+'=0%2C'+escapeProperly(termId);\r\n                        else\r\n                            strDocUrl = strDocUrl + 'FilterData'+filterNo+'=1%2C'+escapeProperly(termId);\r\n                    }\r\n\r\n                    strDocUrl=strDocUrl.replace('Filter=1&', '');\r\n                }\r\n                arrayField=strDocUrl.match('FilterField([0-9]+)=');\r\n                if (!arrayField)\r\n                    strDocUrl=strDocUrl+'&FilterClear=1';\r\n                else\r\n                    strDocUrl=strDocUrl.replace('&FilterClear=1', '');\r\n\r\n                curl.query = strDocUrl;\r\n                strDocUrl = curl.ToString();\r\n\r\n                var ich = strDocUrl.indexOf('?');\r\n                ich = strDocUrl.substr(ich + 1).indexOf('?');\r\n                if (ich >= 0)\r\n                    debugger;\r\n                return strDocUrl;\r\n            }\r\n\r\n            function SelectAndEngage(index)\r\n            {\r\n                for (i = 0 ; i < index ; i++)\r\n                {\r\n                    window.parent.MoveMenuSelection(currentFilterMenu, 1);\r\n                }\r\n                window.parent.EngageSelection(currentFilterMenu, false, false, true);\r\n            }\r\n\r\n            function ToggleVisibility(id)\r\n            {\r\n                // First find the node that was clicked\r\n                // then on the children (there deeper then parent, ie string is longer)\r\n                // open if it's parent is open\r\n                var found = false;\r\n                var opening;\r\n                var baseLength;\r\n                var currLength;\r\n                var currChange = true;\r\n                var currentHierarchy;\r\n                var currentLength;\r\n                for (var i=0;i<currentFilterMenu.childNodes.length;i++)\r\n                {\r\n                    if (found)\r\n                    {\r\n                        currentHierarchy = currentFilterMenu.childNodes[i].getAttribute('hierarchy');\r\n                        if (opening)\r\n                        {\r\n                            currentLength = currentHierarchy.length;\r\n                            if (currentLength > baseLength)\r\n                            {\r\n                                if (currChange)\r\n                                {\r\n                                    // Make it visible\r\n                                    currentFilterMenu.childNodes[i].style.display = '';\r\n                                    // if plus, set currChange false, set currLength to length\r\n                                    if (currentHierarchy.indexOf('+') != -1)\r\n                                    {\r\n                                        currChange = false;\r\n                                        currLength = currentLength;\r\n                                    }\r\n                                    // else continue\r\n                                }\r\n                                else if (currentLength <= currLength)\r\n                                {\r\n                                    // Make it visible\r\n                                    currentFilterMenu.childNodes[i].style.display = '';\r\n                                    // if plus, set currChange false, set currLength to length\r\n                                    if (currentHierarchy.indexOf('+') != -1)\r\n                                    {\r\n                                        currChange= false;\r\n                                        currLength = currentLength;\r\n                                    }\r\n                                    // else set currChange to true\r\n                                    else\r\n                                    {\r\n                                        currChange = true;\r\n                                    }\r\n                                }\r\n                            }\r\n                            else\r\n                            {\r\n                                // Stop processing by setting found to false\r\n                                found = false;\r\n                            }\r\n                        }\r\n                        else\r\n                        {\r\n                            if (currentHierarchy.length > baseLength)\r\n                            {\r\n                                currentFilterMenu.childNodes[i].style.display = 'none';\r\n                            }\r\n                            else\r\n                            {\r\n                                found = false;\r\n                            }\r\n                        }\r\n                    }\r\n                    if (!found && currentFilterMenu.childNodes[i].id == id)\r\n                    {\r\n                        found = true;\r\n                        var spaces = currentFilterMenu.childNodes[i].getAttribute('spaces');\r\n                        var hierarchy = currentFilterMenu.childNodes[i].getAttribute('hierarchy');\r\n                        if (hierarchy.indexOf('+') != -1)\r\n                        {\r\n                            currentFilterMenu.childNodes[i].setAttribute('hierarchy', spaces + '- ');\r\n                            opening = true;\r\n                        }\r\n                        else\r\n                        {\r\n                            currentFilterMenu.childNodes[i].setAttribute('hierarchy', spaces + '+ ');\r\n                            opening = false;\r\n                        }\r\n                        baseLength = hierarchy.length;\r\n                    }\r\n                }\r\n                currentFilterMenu._onDestroy=null;\r\n                window.parent.OMenu(currentFilterMenu, window.parent.filterTable, true, null, -1);\r\n                currentFilterMenu._onDestroy=window.parent.OnMouseOutFilter;\r\n            }\r\n\r\n            function SetCallbackFunctions()\r\n            {\r\n                if (!(window.parent.onSuccessCallbackFunction))\r\n                {\r\n                    ExecuteScriptText(GetCallbackFunctionStrings());\r\n                }\r\n\r\n                if (!(window.parent.onSuccessCallbackFunction))\r\n                {\r\n                    alert('Script did not load in parent window');\r\n                }\r\n            }\r\n\r\n            function GetCallbackFunctionStrings()\r\n            {\r\n                return 'function onSuccessCallbackFunction(result, userContext)' +\r\n                   '{' +\r\n                        \"var level = userContext['level'];\" +\r\n                        \"var view = userContext['view'];\" +\r\n                        \"var id = userContext['id'];\" +\r\n                        \"var filterField = userContext['fieldName'];\" +\r\n                        \"var frameIndex = userContext['frameIndex'];\" +\r\n                        \"var paging = userContext['paging'];\" +\r\n                        \"var filterMenu = userContext['currentFilterMenu'];\" +\r\n                        'if (filterMenu != null)' +\r\n                        '{' +\r\n                            \"if (filterTable != null && filterTable.getAttribute('Name') != null)\" +\r\n                            '{' +\r\n                            \"    var iframe=document.getElementById('FilterIframe'+filterTable.getAttribute('CtxNum')); \" +\r\n                            '    if (iframe != null)' +\r\n                            '    {' +\r\n                            '        var iframeDoc=null;' +\r\n                            '        if (iframe.contentDocument)' +\r\n                            '        {' +\r\n                            '            iframeDoc=iframe.contentDocument;' +\r\n                            '        }' +\r\n                            '        else if (iframe.contentWindow && iframe.contentWindow.document)' +\r\n                            '        {' +\r\n                            '            iframeDoc=iframe.contentWindow.document;' +\r\n                            '        }' +\r\n                            '        else if (iframe.document)' +\r\n                            '        {' +\r\n                            '            iframeDoc=iframe.document;' +\r\n                            '        }' +\r\n                            '        var localPop;' +\r\n                            '        if (iframeDoc && iframeDoc.parentWindow && iframeDoc.parentWindow.PopulateFilterMenu)' +\r\n                                     '{' +\r\n                                        'localPop = iframeDoc.parentWindow.PopulateFilterMenu;' +\r\n                                     '}' +\r\n                                     'else if (iframeDoc && iframeDoc.defaultView && iframeDoc.defaultView.PopulateFilterMenu)' +\r\n                                     '{' +\r\n                                        'localPop = iframeDoc.defaultView.PopulateFilterMenu;' +\r\n                                     '}' +\r\n                            '        if (localPop)' +\r\n                            '        {' +\r\n                            \"          var receivedData = iframeDoc.createElement('SPAN'); \" +\r\n                            '           receivedData.innerHTML = result; ' +\r\n                            '           iframeDoc.body.appendChild(receivedData);' +\r\n                            '            receivedData = iframeDoc.body.lastChild.firstChild;' +\r\n                                        \"localPop(filterField, filterMenu, receivedData, frameIndex, view, level, '', paging == 'true'?'page' + id:id); \" +\r\n                                        'var menus;' +\r\n                                        \"if (paging == 'false')\" +\r\n                                        '{' +\r\n                                            'menus = document.getElementsByName(id);' +\r\n                                        '}' +\r\n                                        'else' +\r\n                                        '{' +\r\n                                            \"menus = document.getElementsByName('page' + id);\" +\r\n                                        '}' +\r\n                                        'if (menus != null)' +\r\n                                        '{' +\r\n                                            'for (var i = menus.length - 1; i >= 0 ; i--)' +\r\n                                            '{' +\r\n                                                'var menu = menus[i];' +\r\n                                                'if (menu != null)' +\r\n                                                '{' +\r\n                                                    \"if (paging == 'false')\" +\r\n                                                    '{' +\r\n                                                        \"   var spaces = menu.getAttribute('spaces');\" +\r\n                                                        \"   menu.removeAttribute('hierarchy');\" +\r\n                                                        \"   menu.setAttribute('hierarchy', spaces + '- ');\" +\r\n                                                    '}' +\r\n                                                    'else' +\r\n                                                    '{' +\r\n                                                        'menu.parentNode.removeChild(menu);' +\r\n                                                    '}' +\r\n                                                '}' +\r\n                                            '}' +\r\n                                        '}' +\r\n\"else alert('No values with: ' + id);\" +\r\n                            '           filterMenu._onDestroy= null;' +\r\n                            '           OMenu(filterMenu, filterTable, true, null, -1);' +\r\n                            '           filterMenu._onDestroy=OnMouseOutFilter;' +\r\n                           '        }' +\r\n\"else alert('no populate filter menu');\" +\r\n                            '    }' +\r\n\"else alert('no IFrame');\" +\r\n                            '}' +\r\n\"else alert('no filter table');\" +\r\n                        '}' +\r\n\"else alert('no filter menu');\" +\r\n                      '}' +\r\n                       'function onFailedCallbackFunction(result){alert(result);}';\r\n            }\r\n\r\n            function ExecuteScriptText(script)\r\n            {\r\n                    var elem = parent.window.document.createElement('SCRIPT');\r\n                    elem.setAttribute('type', 'text/javascript');\r\n                    if (parent.window.browseris.safari)\r\n                    {\r\n                        elem.innerHTML = script;\r\n                    }\r\n                    else\r\n                    {\r\n                        elem.text = script;\r\n                    }\r\n                    window.parent.document.body.appendChild(elem);\r\n            }\r\n\r\n            function PagingPopulateFilterMenu(filterField, id, level, frameIndex, view)\r\n            {\r\n                SetCallbackFunctions();\r\n\r\n                var context = {};\r\n                context['level'] = level;\r\n                context['view'] = view;\r\n                context['id'] = id;\r\n                context['fieldName'] = filterField;\r\n                context['frameIndex'] = frameIndex;\r\n                context['paging'] = 'true';\r\n                context['currentFilterMenu'] = currentFilterMenu;\r\n\r\n                var parameters = {};\r\n                parameters['listId'] = listId;\r\n                parameters['fieldId'] = fieldId;\r\n                parameters['termId'] = id;\r\n                parameters['currentFilteredId'] = currentFilteredId;\r\n                parameters['isIncludeDescendants'] = isIncludeDescendants;\r\n                window.parent.Sys.Net.WebServiceProxy.invoke(webServiceUrl, 'GetRestOfFilteringHierarchy', false, parameters, window.parent.Function.createDelegate(context, window.parent.onSuccessCallbackFunction), window.parent.Function.createDelegate(context, window.parent.onFailedCallbackFunction), context);\r\n            }\r\n\r\n            function DelayedPopulateFilterMenu(filterField, id, level, frameIndex, view)\r\n            {\r\n                var menus=window.parent.document.getElementsByName(id);\r\n                if (menus != null)\r\n                {\r\n                    for (var i = 0 ; i < menus.length; i++)\r\n                    {\r\n                        var menu = menus[i];\r\n                        if (menu != null)\r\n                        {\r\n                            menu.removeAttribute('onExpand');\r\n                            if (window.parent.document.parentWindow)\r\n                            {\r\n                                menu.setAttribute('onExpand', \"javascript:window.frames['\" + frameIndex + \"'].document.parentWindow.ToggleVisibility('\" + id + \"')\");\r\n                            }\r\n                            else\r\n                            {\r\n                                menu.setAttribute('onExpand', \"javascript:window.frames['\" + frameIndex + \"'].document.defaultView.ToggleVisibility('\" + id + \"')\");\r\n                            }\r\n                        }\r\n                    }\r\n                    SetCallbackFunctions();\r\n\r\n                    var context = {};\r\n                    context['level'] = level;\r\n                    context['view'] = view;\r\n                    context['id'] = id;\r\n                    context['fieldName'] = filterField;\r\n                    context['frameIndex'] = frameIndex;\r\n                    context['paging'] = 'false';\r\n                    context['currentFilterMenu'] = currentFilterMenu;\r\n\r\n                    var parameters = {};\r\n                    parameters['listId'] = listId;\r\n                    parameters['fieldId'] = fieldId;\r\n                    parameters['termId'] = id;\r\n                    parameters['currentFilteredId'] = currentFilteredId;\r\n                    parameters['isIncludeDescendants'] = isIncludeDescendants;\r\n                    window.parent.Sys.Net.WebServiceProxy.invoke(webServiceUrl, 'GetNextFilteringHierarchy', false, parameters, window.parent.Function.createDelegate(context, window.parent.onSuccessCallbackFunction), window.parent.Function.createDelegate(context, window.parent.onFailedCallbackFunction), context);\r\n\r\n                }\r\n                else\r\n                {\r\n                    alert('menu == null');\r\n                }\r\n            }\r\n\r\n            function InsertAfter(parentMenu, mi, insertAfter, previousTermsAdded)\r\n            {\r\n                if (insertAfter != null)\r\n                {\r\n                    var found = false;\r\n                    for (var i=0;i<parentMenu.childNodes.length;i++)\r\n                    {\r\n                        var id=parentMenu.childNodes[i].id;\r\n                        if (id == insertAfter && parentMenu.childNodes.length > (i + 1 + previousTermsAdded))\r\n                        {\r\n                            parentMenu.childNodes[i+1].parentNode.insertBefore(mi, parentMenu.childNodes[i+1+previousTermsAdded]);\r\n                            found = true;\r\n                            break;\r\n                        }\r\n                    }\r\n                    if (!found)\r\n                    {\r\n                        window.parent.AChld(parentMenu,mi);\r\n                    }\r\n                }\r\n                else\r\n                {\r\n                    window.parent.AChld(parentMenu, mi);\r\n                }\r\n            }\r\n\r\n            function PopulateFilterMenu(filterField, parentMenu, parentList, frameIndex, view, level, firstKey, insertAfter)\r\n            {\r\n                    var returnVal = '';\r\n\r\n                    var nodesInserted = 0;\r\n                    var currNode = parentList.firstChild;\r\n                    var newLevel = Number(level) + 1;\r\n                    while (currNode != null)\r\n                    {\r\n                        var key = currNode.innerHTML;\r\n                        if (key == '')\r\n                        {\r\n                            key = '0';\r\n                        }\r\n                        currNode = currNode.nextSibling;\r\n                        if (currNode != null)\r\n                        {\r\n                            var strMenuText = currNode.innerHTML;\r\n                            currNode = currNode.nextSibling;\r\n                            if (currNode != null)\r\n                            {\r\n                                var hasChildren = currNode.innerHTML;\r\n                                currNode = currNode.nextSibling;\r\n                                if (currNode != null)\r\n                                {\r\n                                    var highLight = currNode.innerHTML;\r\n                                    currNode = currNode.nextSibling;\r\n                                    if (currNode != null)\r\n                                    {\r\n                                        var termId = currNode.innerHTML;\r\n                                        currNode = currNode.nextSibling;\r\n\r\n                                        if (hasChildren)\r\n                                        {\r\n                                            var strFilterUrl=\"javascript:window.parent.HandleFilter(window.parent.event, '\"+ STSScriptEncode(GetFilterString(view, filterField, key, termId, isIncludeDescendants))+\"')\";\r\n                                            var mi = window.parent.CMOpt(strMenuText, strFilterUrl);\r\n                                            mi.id = termId;\r\n                                            mi.name = termId;\r\n                                            var spaces = '';\r\n                                            var j = 0;\r\n                                            for (j=1 ; j < level ; j++)\r\n                                            {\r\n                                                spaces = spaces + '&nbsp;';\r\n                                            }\r\n                                            mi.setAttribute('spaces', spaces);\r\n\r\n                                            var command;\r\n\r\n                                            if (window.parent.document.parentWindow)\r\n                                            {\r\n                                                command = \"javascript:window.frames['\" + frameIndex + \"'].document.parentWindow.DelayedPopulateFilterMenu('\" + filterField + \"','\" + termId + \"','\" + newLevel + \"','\" + frameIndex + \"','\" + view + \"', \" + isIncludeDescendants + \")\";\r\n                                            }\r\n                                            else\r\n                                            {\r\n                                                command = \"javascript:window.frames['\" + frameIndex + \"'].document.defaultView.DelayedPopulateFilterMenu('\" + filterField + \"','\" + termId + \"','\" + newLevel + \"','\" + frameIndex + \"','\" + view + \"', \" + isIncludeDescendants + \")\";\r\n                                            }\r\n                                            mi.setAttribute('name',termId);\r\n                                            mi.setAttribute('onExpand', command);\r\n                                            mi.setAttribute('hierarchy', spaces + '+ ');\r\n                                            InsertAfter(parentMenu, mi, insertAfter, nodesInserted++);\r\n                                        }\r\n                                        else\r\n                                        {\r\n                                            var strFilterUrl=\"javascript:window.parent.HandleFilter(window.parent.event, '\"+\tSTSScriptEncode(GetFilterString(view, filterField, key, termId, isIncludeDescendants))+\"')\";\r\n                                            var spaces = ' ';\r\n                                            var j = 0;\r\n                                            for (j=0 ; j < level ; j++)\r\n                                            {\r\n                                                spaces = spaces + '&nbsp;';\r\n                                            }\r\n                                            var mi=window.parent.CMOpt(strMenuText, strFilterUrl);\r\n                                            mi.setAttribute('spaces', spaces);\r\n                                            mi.setAttribute('hierarchy', spaces);\r\n                                            InsertAfter(parentMenu, mi, insertAfter, nodesInserted++);\r\n                                        }\r\n\r\n                                        if (highLight)\r\n                                        {\r\n                                            mi.setAttribute('checked', 'true');\r\n                                        }\r\n                                    }\r\n                                }\r\n                            }\r\n                        }\r\n                    }\r\n                    var paged = parentList.getAttribute('paging');\r\n                    var lastTermId = parentList.getAttribute('lastTermId');\r\n                    if (paged == 'true')\r\n                    {\r\n                        var mi = window.parent.CMOpt('', '');\r\n                        mi.id = 'page' + lastTermId;\r\n                        mi.name = 'page' + lastTermId;\r\n                        var spaces = '';\r\n                        var j = 0;\r\n                        for (j=1 ; j < level ; j++)\r\n                        {\r\n                            spaces = spaces + '&nbsp;';\r\n                        }\r\n                        if (window.parent.document.parentWindow)\r\n                        {\r\n                            command = \"javascript:window.frames['\" + frameIndex + \"'].document.parentWindow.PagingPopulateFilterMenu('\" + filterField + \"','\" + lastTermId + \"','\" + level + \"','\" + frameIndex + \"','\" + view + \"', \" + !isIncludeDescendants + \")\";\r\n                        }\r\n                        else\r\n                        {\r\n                            command = \"javascript:window.frames['\" + frameIndex + \"'].document.defaultView.PagingPopulateFilterMenu('\" + filterField + \"','\" + lastTermId + \"','\" + level + \"','\" + frameIndex + \"','\" + view + \"', \" + !isIncludeDescendants + \")\";\r\n                        }\r\n                        mi.setAttribute('name','page' + lastTermId);\r\n                        mi.setAttribute('onExpand', command);\r\n                        mi.setAttribute('spaces', spaces);\r\n                        mi.setAttribute('hierarchy', spaces + 'More');\r\n                        InsertAfter(parentMenu, mi, insertAfter, nodesInserted++);\r\n                    }\r\n\r\n                    return returnVal;\r\n            }\r\n\r\n            var includeMenu;\r\n\r\n            function InsertDescendantMenu(parentMenu, fieldName, view, descendantsKey)\r\n            {\r\n                var enabled = false;\r\n                isIncludeDescendants = false;\r\n                var text = '" + SPEncode.ScriptEncode(Resources.GetString("FilterMenueIncludeDescendants")) + "';\r\n                currentFilterMenu = window.parent.currentFilterMenu;\r\n\r\n                var strUrl = window.parent.DeferCall('GetSource2', null, window.parent.ctxFilter != null ? window.parent.ctxFilter.clvp : null);\r\n                if (strUrl == null)\r\n                    strUrl = window.parent.window.location.href;\r\n                var url = strUrl;\r\n                var arrayField = url.match('FilterField([0-9]+)='+fieldName);\r\n                if (arrayField !=null)\r\n                {\r\n                    var index = arrayField[1];\r\n                    enabled = true;\r\n                    arrayField = url.match('FilterData'+index+'=([^&]*)');\r\n                    if (arrayField)\r\n                    {\r\n                        filterData = unescapeProperly(arrayField[1]);\r\n                        var firstComma = filterData.indexOf(',');\r\n                        var includeDescendants;\r\n                        var key;\r\n                        if (firstComma != -1)\r\n                        {\r\n                            includeDescendants = filterData.substr(0,firstComma);\r\n                            termId = filterData.substr(firstComma+1, filterData.length);\r\n                        }\r\n                        else\r\n                        {\r\n                            includeDescendants = filterData;\r\n                            filterData = '';\r\n                            key = '';\r\n                        }\r\n                        if (includeDescendants != null && includeDescendants == '1')\r\n                        {\r\n                            text = '" + SPEncode.ScriptEncode(Resources.GetString("FilterMenueExcludeDescendants")) + "';\r\n                            isIncludeDescendants = true;\r\n                        }\r\n                    }\r\n                }\r\n                includeMenu=window.parent.CAMOpt(parentMenu, text, \"javascript:alert('Menu not set');\", '/_layouts/images/' + (isIncludeDescendants?'IncludeDescendantsSelected':'IncludeDescendants') + '.png');\r\n                if (enabled)\r\n                {\r\n                    var descendantUrl = GetFilterString(view, fieldName, descendantsKey, termId, !isIncludeDescendants);\r\n                    if (descendantUrl.length < 2048)\r\n                    {\r\n                        includeMenu.setAttribute('onMenuClick', \"javascript:window.parent.HandleFilter(window.parent.event, '\"+STSScriptEncode(descendantUrl)+\"')\");\r\n                    }\r\n                    else\r\n                    {\r\n                        enabled = false;\r\n                    }\r\n                }\r\n                includeMenu.setAttribute('enabled', enabled);\r\n            }\r\n\r\n            function GetFilterKey(fieldName)\r\n            {\r\n                var strUrl = window.parent.DeferCall('GetSource2', null, window.parent.ctxFilter != null ? window.parent.ctxFilter.clvp : null);\r\n                if (strUrl == null)\r\n                    strUrl = window.parent.window.location.href;\r\n                var url = strUrl;\r\n                var arrayField = url.match('FilterField([0-9]+)='+fieldName);\r\n                if (arrayField !=null)\r\n                {\r\n                    var index = arrayField[1];\r\n                    arrayField = url.match('FilterValue'+index+'=([^&]*)');\r\n                    if (arrayField != null)\r\n                    {\r\n                        var allKeys = unescapeProperly(arrayField[1]);\r\n                        if (allKeys != null)\r\n                        {\r\n                            var firstKey;\r\n                            var firstComma = allKeys.lastIndexOf(',');\r\n                            if (firstComma != -1)\r\n                            {\r\n                                firstKey = allKeys.substr(firstComma+1);\r\n                            }\r\n                            else\r\n                            {\r\n                                firstKey = allKeys;\r\n                            }\r\n                            return firstKey;\r\n                        }\r\n                    }\r\n                }\r\n\r\n                return '';\r\n            }\r\n\r\n            function CustomPopulateFilterMenu(parentMenu, parentList, frameIndex, view, fieldName)\r\n            {\r\n                currentFilteredId = parentList.getAttribute('currentlyFilteredId');\r\n                isIncludeDescendants = parentList.getAttribute('isIncludeDescendants');\r\n                var escapedFieldName = escapeProperly(fieldName);\r\n                var descendantsKey = parentList.getAttribute('descendantsKey');\r\n                InsertDescendantMenu(parentMenu, escapedFieldName, view, descendantsKey);\r\n\r\n                var firstKey = GetFilterKey(escapedFieldName);\r\n                webServiceUrl = parentList.getAttribute('serviceUrl');\r\n                listId = parentList.getAttribute('listId');\r\n                fieldId = parentList.getAttribute('fieldId');\r\n                var filteredDescendants = PopulateFilterMenu(escapedFieldName, parentMenu, parentList, frameIndex, view, 1, firstKey);\r\n            }";
	}

	private string GetFilterHtml(TermStore termStore, TermSet termSet, Term parentTerm, Guid startingId, Guid filteredId, bool includeCurrentTerm, bool isIncludeDescendants)
	{
		bool tickAll = false;
		if (isIncludeDescendants && parentTerm != null)
		{
			if (parentTerm.Id == filteredId)
			{
				tickAll = true;
			}
			else if (filteredId != Guid.Empty)
			{
				Term term = termSet.GetTerm(filteredId);
				if (parentTerm.GetIsDescendantOf(term))
				{
					tickAll = true;
				}
			}
		}
		bool hasMoreItemsAfter = true;
		StringBuilder stringBuilder = new StringBuilder();
		Guid lastId = Guid.Empty;
		Guid currentNodeId = startingId;
		bool hasMoreItemsBefore;
		TermCollection termCollection = ((parentTerm != null) ? parentTerm.GetTerms(currentNodeId, 20, includeCurrentTerm, pagingforward: true, out hasMoreItemsBefore, out hasMoreItemsAfter) : termSet.GetTerms(currentNodeId, 20, includeCurrentTerm, pagingforward: true, out hasMoreItemsBefore, out hasMoreItemsAfter));
		GetInnerFilterHtmlFromCollection(termStore, termCollection, stringBuilder, filteredId, tickAll, isIncludeDescendants, out lastId);
		if (termCollection.Count > 0)
		{
			currentNodeId = termCollection[checked(termCollection.Count - 1)].Id;
		}
		StringBuilder stringBuilder2 = new StringBuilder();
		stringBuilder2.Append("<ul paging='");
		stringBuilder2.Append(hasMoreItemsAfter ? "true" : "false");
		stringBuilder2.Append("' lastTermId='");
		stringBuilder2.Append(lastId.ToString());
		stringBuilder2.Append("'>");
		stringBuilder2.Append(stringBuilder.ToString());
		stringBuilder2.Append("</ul>");
		return stringBuilder2.ToString();
	}

	internal string GetNextPageFilteringHtml(Guid termId, Guid currentFilteredId, bool isIncludeDescendants)
	{
		TaxonomySession taxonomySession = new TaxonomySession(Site);
		TermStore termStore = taxonomySession.TermStores[SspId];
		TermSet termSet = termStore.GetTermSet(TermSetId);
		Term term = termSet.GetTerm(termId);
		Term parentTerm = null;
		if (term != null)
		{
			parentTerm = term.Parent;
		}
		return GetFilterHtml(termStore, termSet, parentTerm, termId, currentFilteredId, includeCurrentTerm: false, isIncludeDescendants);
	}

	private void GetInnerFilterHtmlFromCollection(TermStore termStore, TermCollection childTerms, StringBuilder sb, Guid filteredId, bool tickAll, bool isIncludeDescendants, out Guid lastId)
	{
		lastId = Guid.Empty;
		foreach (Term childTerm in childTerms)
		{
			AppendChildrenTableData(termStore, sb, childTerm, filteredId, tickAll, isIncludeDescendants);
			lastId = childTerm.Id;
		}
	}

	internal string GetFilteringHtml(Guid termId, Guid currentFilteredId, bool isIncludeDescendants)
	{
		TaxonomySession taxonomySession = new TaxonomySession(Site);
		TermStore termStore = taxonomySession.TermStores[SspId];
		TermSet termSet = termStore.GetTermSet(TermSetId);
		Term term = termSet.GetTerm(termId);
		return GetFilterHtml(termStore, termSet, term, Guid.Empty, currentFilteredId, includeCurrentTerm: true, isIncludeDescendants);
	}

	private void GetFilterData(string queryString, out bool isIncludeDescendants, out Guid currentlyFilteredId)
	{
		isIncludeDescendants = false;
		currentlyFilteredId = Guid.Empty;
		Regex regex = new Regex("FilterField([0-9]+)=" + SPHttpUtility.UrlKeyValueEncode(base.InternalName) + "&");
		Match match = regex.Match(queryString);
		if (!match.Success)
		{
			return;
		}
		Regex regex2 = new Regex("FilterData" + match.Groups[1].Value + "=([^&]*)[&]*");
		Match match2 = regex2.Match(queryString);
		if (!match2.Success)
		{
			return;
		}
		string text = SPHttpUtility.UrlPathDecode(match2.Groups[1].Value, allowHashParameter: true);
		string[] array = text.Split(',');
		if (array.Length == 2)
		{
			isIncludeDescendants = array[0].Equals("1");
			try
			{
				currentlyFilteredId = new Guid(array[1]);
			}
			catch (FormatException)
			{
			}
		}
	}

	public static string GetFilteringHtml(string filterValues, SPField field, string queryStr)
	{
		checked
		{
			if (field is TaxonomyField taxonomyField && !string.IsNullOrEmpty(filterValues) && !taxonomyField.IsKeyword)
			{
				taxonomyField.GetFilterData(queryStr, out var isIncludeDescendants, out var currentlyFilteredId);
				using SPSite site = new SPSite(taxonomyField.Fields.Web.Site.ID);
				TaxonomySession taxonomySession = new TaxonomySession(site);
				TermStore termStore = taxonomySession.TermStores[taxonomyField.SspId];
				TermSet termSet = termStore.GetTermSet(taxonomyField.TermSetId);
				bool hasMoreItemsAfter = true;
				bool flag = false;
				int num = 0;
				Guid lastId = Guid.Empty;
				bool includingCurrentNode = true;
				StringBuilder stringBuilder = new StringBuilder();
				TermCollection termCollection = null;
				bool hasMoreItemsBefore;
				if (taxonomyField.AnchorId != Guid.Empty)
				{
					Term term = termStore.GetTerm(taxonomyField.TermSetId, taxonomyField.AnchorId);
					if (term != null)
					{
						termCollection = term.GetTerms(lastId, 20 - num, includingCurrentNode, pagingforward: true, out hasMoreItemsBefore, out hasMoreItemsAfter);
					}
					else
					{
						termCollection = new TermCollection(new Collection<Term>());
						hasMoreItemsAfter = false;
					}
				}
				else
				{
					termCollection = termSet.GetTerms(lastId, 20 - num, includingCurrentNode, pagingforward: true, out hasMoreItemsBefore, out hasMoreItemsAfter);
				}
				includingCurrentNode = false;
				taxonomyField.GetInnerFilterHtmlFromCollection(termStore, termCollection, stringBuilder, currentlyFilteredId, tickAll: false, isIncludeDescendants, out lastId);
				if (termCollection.Count > 0)
				{
					lastId = termCollection[termCollection.Count - 1].Id;
				}
				StringBuilder stringBuilder2 = new StringBuilder();
				stringBuilder2.Append("<ul ID=\"diidFilterCustomTable\" listId=\"");
				stringBuilder2.Append(taxonomyField.ParentList.ID.ToString());
				stringBuilder2.Append("\" currentlyFilteredId=\"");
				stringBuilder2.Append(currentlyFilteredId.ToString());
				stringBuilder2.Append("\" isIncludeDescendants=\"");
				stringBuilder2.Append(isIncludeDescendants ? "true" : "false");
				stringBuilder2.Append("\" fieldId=\"");
				stringBuilder2.Append(taxonomyField.Id.ToString());
				stringBuilder2.Append("\" serviceUrl=\"");
				stringBuilder2.Append(TaxonomyInternalService.GetWebServiceUrl(taxonomyField.Web).AbsoluteUri);
				stringBuilder2.Append("\" paging=\"");
				stringBuilder2.Append((hasMoreItemsAfter || flag) ? "true" : "false");
				stringBuilder2.Append("\" lastTermId='");
				stringBuilder2.Append((lastId == Guid.Empty) ? string.Empty : lastId.ToString());
				stringBuilder2.Append("' descendantsKey=\"");
				if (currentlyFilteredId != Guid.Empty)
				{
					int[] wssIdsOfTerm = GetWssIdsOfTerm(site, taxonomyField.SspId, taxonomyField.TermSetId, currentlyFilteredId, !isIncludeDescendants, 500);
					if (wssIdsOfTerm.Length > 0)
					{
						bool flag2 = true;
						int[] array = wssIdsOfTerm;
						foreach (int num2 in array)
						{
							if (flag2)
							{
								flag2 = false;
							}
							else
							{
								stringBuilder2.Append(",");
							}
							stringBuilder2.Append(num2.ToString(CultureInfo.InvariantCulture));
						}
					}
					else
					{
						stringBuilder2.Append("0");
					}
				}
				stringBuilder2.Append("\">");
				stringBuilder2.Append(stringBuilder.ToString());
				stringBuilder2.Append("</ul>");
				return stringBuilder2.ToString();
			}
			return filterValues;
		}
	}

	private static bool GetGuidOfWssIdFromHiddenList(SPSite site, int id, bool elevateIfNecessary, out Guid termSetId, out Guid termId)
	{
		ULS.SendTraceTag(829978725u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "The wssId could not be found in the cache, retreiving from hidden list");
		bool result = false;
		Guid guid = Guid.Empty;
		Guid guid2 = Guid.Empty;
		SPList sPList = null;
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.WexKmTrainBasedFlight))
		{
			using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
			{
				try
				{
					sPList = GetLookupList(site);
					if (sPList != null)
					{
						SPListItem itemById = sPList.GetItemById(id);
						guid = new Guid((string)itemById["IdForTerm"]);
						guid2 = new Guid((string)itemById["IdForTermSet"]);
						result = true;
					}
					else
					{
						ULS.SendTraceTag(829978935u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "The taxonomy hidden lookuplist could not be found");
						result = false;
					}
				}
				catch (UnauthorizedAccessException)
				{
					if (elevateIfNecessary)
					{
						Guid localTermSetId = Guid.Empty;
						Guid localTermId = Guid.Empty;
						bool retVal = false;
						SPSecurity.RunWithElevatedPrivileges(delegate
						{
							using SPSite site2 = new SPSite(site.ID);
							retVal = GetGuidOfWssIdFromHiddenList(site2, id, elevateIfNecessary: false, out localTermSetId, out localTermId);
						});
						termSetId = localTermSetId;
						termId = localTermId;
						return retVal;
					}
				}
				catch (ArgumentException)
				{
					ULS.SendTraceTag(829978934u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "The wss id could not be found");
					result = false;
				}
			}
		}
		else
		{
			try
			{
				sPList = GetLookupList(site);
			}
			catch (UnauthorizedAccessException)
			{
				if (elevateIfNecessary)
				{
					Guid localTermSetId2 = Guid.Empty;
					Guid localTermId2 = Guid.Empty;
					bool retVal2 = false;
					SPSecurity.RunWithElevatedPrivileges(delegate
					{
						using SPSite site2 = new SPSite(site.ID);
						retVal2 = GetGuidOfWssIdFromHiddenList(site2, id, elevateIfNecessary: false, out localTermSetId2, out localTermId2);
					});
					termSetId = localTermSetId2;
					termId = localTermId2;
					return retVal2;
				}
			}
			if (sPList != null)
			{
				try
				{
					SPListItem itemById2 = sPList.GetItemById(id);
					guid = new Guid((string)itemById2["IdForTerm"]);
					guid2 = new Guid((string)itemById2["IdForTermSet"]);
					result = true;
				}
				catch (ArgumentException)
				{
					ULS.SendTraceTag(829978934u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "The wss id could not be found");
					result = false;
				}
			}
			else
			{
				ULS.SendTraceTag(829978935u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "The taxonomy hidden lookuplist could not be found");
				result = false;
			}
		}
		termId = guid;
		termSetId = guid2;
		return result;
	}

	internal static bool GetGuidOfWssId(SPSite site, int id, out Guid termId)
	{
		termId = Guid.Empty;
		ULS.SendTraceTag(829978723u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Trying to get wss Id from cache");
		TaxonomySession taxonomySession = new TaxonomySession(site);
		foreach (TermStore termStore in taxonomySession.TermStores)
		{
			if (termStore.Cache.WssIdCache.TryGetTermSetAndTermId(site.ID, id, out var _, out termId))
			{
				return true;
			}
		}
		return false;
	}

	internal static bool GetGuidOfWssId(SPSite site, Guid sspId, int id, out string termId)
	{
		termId = Guid.Empty.ToString();
		ULS.SendTraceTag(1634165552u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Trying to get wss Id from cache");
		TaxonomySession taxonomySession = new TaxonomySession(site);
		TermStore termStore = null;
		try
		{
			termStore = taxonomySession.TermStores[sspId];
		}
		catch (ArgumentException)
		{
		}
		if (termStore != null && termStore.Cache.WssIdCache.TryGetTermSetAndTermId(site.ID, id, out var termSet, out var termId2))
		{
			termId = termId2.ToString();
			return true;
		}
		bool guidOfWssIdFromHiddenList = GetGuidOfWssIdFromHiddenList(site, id, elevateIfNecessary: true, out termSet, out termId2);
		if (guidOfWssIdFromHiddenList)
		{
			if (termStore != null)
			{
				List<int> itemIds = null;
				TryGetWssIdsOfTerm(site, termStore, termSet, termId2, 100, out itemIds);
			}
			termId = termId2.ToString();
		}
		return guidOfWssIdFromHiddenList;
	}

	private static SPQuery BuildQueryForTerm(Guid term, int limit, bool useIndex)
	{
		SPQuery sPQuery = new SPQuery();
		StringBuilder stringBuilder = new StringBuilder("<View Scope=\"RecursiveAll\"><Query><Where><Eq><FieldRef Name=\"");
		stringBuilder.Append("IdForTerm");
		stringBuilder.Append("\"></FieldRef><Value Type=\"Text\">");
		stringBuilder.Append(term.ToString());
		stringBuilder.Append("</Value></Eq></Where>");
		stringBuilder.Append(useIndex ? ContentIterator.ItemEnumerationOrderByNVPField : ContentIterator.ItemEnumerationOrderByID);
		stringBuilder.Append("</Query></View>");
		sPQuery.ViewXml = stringBuilder.ToString();
		sPQuery.RowLimit = ((limit > 0) ? checked((uint)limit) : 0u);
		return sPQuery;
	}

	private static bool TryGetWssIdsOfTerm(SPSite site, TermStore termStore, Guid termSet, Guid term, int limit, out List<int> itemIds)
	{
		if (termStore != null)
		{
			Term term2 = termStore.GetTerm(term);
			if (term2 != null)
			{
				term = term2.Id;
			}
		}
		if (termStore != null && termStore.Cache.WssIdCache.TryGetWssIds(site.ID, termSet, term, out itemIds))
		{
			if (itemIds != null)
			{
				return true;
			}
			return false;
		}
		ULS.SendTraceTag(829978977u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Trying to get taxonomy Guid from lookuplist");
		List<int> delegateItemIds = new List<int>();
		bool returnValue = false;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite site2 = new SPSite(site.ID);
			SPList sPList = GetLookupList(site2);
			if (sPList != null)
			{
				bool indexed = sPList.Fields.GetField("IdForTerm").Indexed;
				SPQuery query = BuildQueryForTerm(term, limit, indexed);
				SPListItemCollection items = sPList.GetItems(query);
				returnValue = false;
				if (items.Count > 0)
				{
					foreach (SPListItem item in items)
					{
						Guid guid = new Guid(item["IdForTermSet"].ToString());
						if (guid == termSet)
						{
							delegateItemIds.Add(item.ID);
							returnValue = true;
						}
					}
					if (termStore != null)
					{
						termStore.Cache.WssIdCache.Add(site.ID, termSet, term, delegateItemIds);
					}
				}
				if (!returnValue)
				{
					ULS.SendTraceTag(829978978u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Taxonomy Guid not found");
				}
				return;
			}
			ULS.SendTraceTag(829978980u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Hidden list did not exist when trying to get the WssId for a term");
			throw new MemberAccessException();
		});
		itemIds = delegateItemIds;
		return returnValue;
	}

	internal bool GetWssIdsOfTerm(Guid localSspId, Guid termId, out List<int> itemIds)
	{
		SPSite site = Fields.Web.Site;
		itemIds = null;
		ULS.SendTraceTag(829978937u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Trying to get taxonomy Guid from cache");
		TaxonomySession taxonomySession = new TaxonomySession(Site);
		TermStore termStore = null;
		bool flag = false;
		if (localSspId == Guid.Empty)
		{
			Term term = taxonomySession.GetTerm(termId);
			if (term != null)
			{
				termStore = term.TermStore;
			}
			else
			{
				if (!IsKeyword || taxonomySession.OfflineTermStoreNames.Count == 0)
				{
					return false;
				}
				flag = true;
			}
		}
		else
		{
			try
			{
				termStore = taxonomySession.TermStores[localSspId];
			}
			catch (ArgumentException)
			{
				if (taxonomySession.OfflineTermStoreNames.Count > 0)
				{
					flag = true;
				}
			}
		}
		if (termStore != null || flag)
		{
			return TryGetWssIdsOfTerm(site, termStore, IsKeyword ? Guid.Empty : TermSetId, termId, 100, out itemIds);
		}
		return false;
	}

	internal string GetPathForTerm(Term term)
	{
		if (AnchorId != Guid.Empty)
		{
			Term term2 = term.TermStore.GetTerm(AnchorId);
			if (term2 != null)
			{
				return term.GetPath(term.TermStore.WorkingLanguage, term2.InternalId);
			}
			return string.Empty;
		}
		return term.GetPath(term.TermStore.WorkingLanguage);
	}

	internal static void UpdateHiddenListItem(SPListItem item, Term term, bool isKeywordField, ref List<int> listItemIdsForCatalogPush)
	{
		ULS.SendTraceTag(829978983u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Updating item in hidden list");
		bool flag = false;
		bool flag2 = false;
		do
		{
			if (flag)
			{
				ULS.SendTraceTag(1884424u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Fetching latest version of hidden list item");
				SPList parentList = item.ParentList;
				item = parentList.GetItemByIdAllFields(item.ID);
			}
			flag = false;
			int defaultLanguage = term.TermStore.DefaultLanguage;
			if (term == null)
			{
				ULS.SendTraceTag(829978985u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "There was an invalid termID in the hidden list.  The hidden item was {0}", item.Url);
				return;
			}
			item["IdForTermStore"] = term.TermStore.Id;
			item["IdForTerm"] = term.Id;
			string value = (string)(item["Title"] = term.GetDefaultLabel(defaultLanguage));
			item["Term"] = term.GetDefaultLabel(defaultLanguage);
			if (isKeywordField)
			{
				item["Path"] = value;
			}
			else
			{
				item["Path"] = GetConcatenatedPath(term.GetPath());
			}
			string labelInfo = "";
			string pathInfo = "";
			term.GetSearchData(!isKeywordField, out pathInfo, out labelInfo);
			string strA = item["CatchAllData"] as string;
			item["CatchAllData"] = pathInfo;
			if (string.CompareOrdinal(strA, item["CatchAllData"] as string) != 0)
			{
				listItemIdsForCatalogPush.Add(item.ID);
			}
			item["CatchAllDataLabel"] = labelInfo;
			foreach (SPField field in item.ParentList.Fields)
			{
				if (field.Title.StartsWith("Term", StringComparison.Ordinal))
				{
					int result = 0;
					if (int.TryParse(field.Title.Substring("Term".Length), out result))
					{
						item[field.Title] = term.GetEffectiveDefaultLabel(result);
					}
				}
				else
				{
					if (!field.Title.StartsWith("Path", StringComparison.Ordinal))
					{
						continue;
					}
					int result2 = 0;
					if (int.TryParse(field.Title.Substring("Path".Length), out result2))
					{
						if (isKeywordField)
						{
							item[field.Title] = term.GetEffectiveDefaultLabel(result2);
						}
						else
						{
							item[field.Title] = GetConcatenatedPath(term.GetPath(result2));
						}
					}
					else if (isKeywordField)
					{
						item[field.Title] = term.GetEffectiveDefaultLabel(defaultLanguage);
					}
					else
					{
						item[field.Title] = GetConcatenatedPath(term.GetPath());
					}
				}
			}
			try
			{
				item.Update();
			}
			catch (SPException ex)
			{
				if (flag2 || (ex.ErrorCode != -2130575339 && ex.ErrorCode != -2130575305))
				{
					throw;
				}
				ULS.SendTraceTag(1884425u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Save conflict while updating the hidden list.  Retrying.");
				flag = true;
				flag2 = true;
			}
			if (item.FileSystemObjectType == SPFileSystemObjectType.Folder)
			{
				throw new InvalidOperationException();
			}
		}
		while (flag);
		ULS.SendTraceTag(829978987u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Item updated in hidden list");
	}

	private static string GetConcatenatedPath(string currentPath)
	{
		string text = RedelimitPath(currentPath);
		if (text.Length < 255)
		{
			return text;
		}
		string text2 = string.Empty;
		string text3 = string.Empty;
		string[] array = text.Split(':');
		bool flag = true;
		int num = 0;
		bool flag2 = false;
		string result = string.Empty;
		checked
		{
			while (!flag2)
			{
				string text4 = ((!flag) ? array[num] : array[array.Length - 1 - num]);
				if (string.IsNullOrEmpty(text2))
				{
					text2 = array[array.Length - 1];
				}
				else if (text4.Length + text3.Length + text2.Length + 6 < 255)
				{
					if (!flag)
					{
						text3 = (string.IsNullOrEmpty(text3) ? text4 : (text3 + ':' + text4));
					}
					else
					{
						text2 = text4 + ':' + text2;
					}
				}
				else
				{
					result = ((text3.Length != 0) ? (text3 + ':' + "..." + ':' + text2) : ((text2.Length >= 251) ? text2 : ("..." + ':' + text2)));
					flag2 = true;
				}
				if (!flag)
				{
					num++;
				}
				flag = !flag;
			}
			return result;
		}
	}

	private static string RedelimitPath(string path)
	{
		string result = path;
		if (!string.IsNullOrEmpty(path))
		{
			result = path.Replace(';', ':');
		}
		return result;
	}

	internal static int AddTaxonomyGuidToWss(SPSite site, Term term, bool isKeywordField)
	{
		ULS.SendTraceTag(829978989u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Adding term to hidden list");
		Guid termSetId;
		if (isKeywordField)
		{
			termSetId = Guid.Empty;
		}
		else
		{
			termSetId = term.TermSet.Id;
		}
		int itemId = -1;
		Guid siteId = site.ID;
		SPUtility.ValidateFormDigest();
		bool contentTypeSetInQueryString = false;
		bool flag = false;
		if (SPContext.Current != null)
		{
			contentTypeSetInQueryString = SPContext.Current.ContentTypeSetInQueryString;
			SPContext.Current.ContentTypeSetInQueryString = false;
			flag = true;
		}
		try
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(siteId);
				sPSite.RootWeb.AllowUnsafeUpdates = true;
				itemId = AddTaxonomyGuidToWssCore(sPSite, term, termSetId, isKeywordField);
				List<int> wssIds = new List<int> { itemId };
				term.TermStore.Cache.WssIdCache.Add(site.ID, termSetId, term.Id, wssIds);
				sPSite.RootWeb.AllowUnsafeUpdates = false;
			});
		}
		finally
		{
			if (flag)
			{
				SPContext.Current.ContentTypeSetInQueryString = contentTypeSetInQueryString;
			}
		}
		return itemId;
	}

	internal static int AddTaxonomyGuidToWssCore(SPSite elevatedSite, Term term, Guid termSetId, bool isKeywordField)
	{
		SPList sPList = GetLookupList(elevatedSite);
		List<int> listItemIdsForCatalogPush = new List<int>();
		TaxonomyFeatureReceiver.EnsureHiddenListFieldsIndexed(sPList);
		SPListItem sPListItem = sPList.AddItem();
		sPListItem["IdForTerm"] = term.Id;
		sPListItem["IdForTermSet"] = termSetId;
		UpdateHiddenListItem(sPListItem, term, isKeywordField, ref listItemIdsForCatalogPush);
		try
		{
			term.TermStore.AddUsedTerm(elevatedSite.WebApplication.Id, elevatedSite.ContentDatabase.Id, elevatedSite.ID, termSetId, term.Id);
		}
		catch (TermStoreOperationException ex)
		{
			ULS.SendTraceTag(2885763u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "TermStoreOperationException: Failed to add used term to taxonomy service for site {0}. {1}", elevatedSite.Url, ex.ToString());
		}
		List<int> list = new List<int>();
		list.Add(sPListItem.ID);
		term.TermStore.Cache.WssIdCache.Add(elevatedSite.ID, termSetId, term.Id, list);
		return sPListItem.ID;
	}

	internal static bool TryGetHiddenList(SPSite site, out SPList list)
	{
		list = null;
		SPWeb rootWeb = site.RootWeb;
		if (rootWeb != null && rootWeb.Provisioned && rootWeb.Properties.ContainsKey("TaxonomyHiddenList"))
		{
			list = rootWeb.Lists[new Guid(rootWeb.Properties["TaxonomyHiddenList"])];
			return true;
		}
		return false;
	}

	internal static void EnsureHiddenListLCIDs(SPList hiddenList)
	{
		ULS.SendTraceTag(1714845745u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Ensuring fields on hidden list of site {0}.", hiddenList.ParentWeb.Site.Url);
		try
		{
			foreach (SPLanguage globalInstalledLanguage in SPLanguageSettings.GetGlobalInstalledLanguages(hiddenList.ParentWeb.Site.CompatibilityLevel))
			{
				int lCID = globalInstalledLanguage.LCID;
				try
				{
					SPField field = hiddenList.Fields.GetField("Path" + globalInstalledLanguage.LCID.ToString(CultureInfo.InvariantCulture));
					ULS.SendTraceTag(1714845746u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Found field {0}.", field.Title);
				}
				catch (ArgumentException)
				{
					ULS.SendTraceTag(1714845747u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Adding field for LCID {0}.", lCID);
					hiddenList.Fields.Add("Term" + lCID.ToString(CultureInfo.InvariantCulture), SPFieldType.Text, bRequired: false);
					hiddenList.Fields.Add("Path" + lCID.ToString(CultureInfo.InvariantCulture), SPFieldType.Text, bRequired: false);
					hiddenList.Update();
				}
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1714845748u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Failed to add field to hidden list in site {0}, error was {1}.", hiddenList.ParentWeb.Site.Url, ex2.Message);
		}
	}

	internal static void UpdateHiddenListColumns(SPList hiddenList, Dictionary<int, bool> languagesAdded)
	{
		ULS.SendTraceTag(829978997u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Updating columns on the hidden list");
		foreach (int key in languagesAdded.Keys)
		{
			try
			{
				hiddenList.Fields.Add("Term" + key.ToString(CultureInfo.InvariantCulture), SPFieldType.Text, bRequired: false);
				hiddenList.Fields.Add("Path" + key.ToString(CultureInfo.InvariantCulture), SPFieldType.Text, bRequired: false);
				hiddenList.Update();
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(1714845749u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Could not add LCID {0} to hidden list.  Error was {1}", key, ex.Message);
			}
			catch (ArgumentException ex2)
			{
				ULS.SendTraceTag(1714845750u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Could not add LCID {0} to hidden list.  Error was {1}", key, ex2.Message);
			}
			catch (InvalidOperationException ex3)
			{
				ULS.SendTraceTag(1714845751u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Could not add LCID {0} to hidden list.  Error was {1}", key, ex3.Message);
			}
		}
		ULS.SendTraceTag(829978998u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Updated columns on the hidden list");
	}

	internal static Guid GetLookupListId(SPSite site)
	{
		SPWeb rootWeb = site.RootWeb;
		if (rootWeb.Properties.ContainsKey("TaxonomyHiddenList"))
		{
			try
			{
				return new Guid(rootWeb.Properties["TaxonomyHiddenList"]);
			}
			catch (FormatException)
			{
				ULS.SendTraceTag(1684173875u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Web HIDDEN_LIST_ID not a guid.");
			}
		}
		Guid empty = Guid.Empty;
		SPList sPList = GetLookupList(site);
		return sPList.ID;
	}

	private static SPList GetLookupListHelper(SPSite site)
	{
		SPWeb rootWeb = site.RootWeb;
		Guid value = Guid.Empty;
		if (!lookupListIDs.TryGetValue(site.ID, out value))
		{
			if (rootWeb.Properties.ContainsKey("TaxonomyHiddenList"))
			{
				try
				{
					value = new Guid(rootWeb.Properties["TaxonomyHiddenList"]);
					lookupListIDs[site.ID] = value;
					try
					{
						return rootWeb.Lists[value];
					}
					catch (SPException)
					{
						ULS.SendTraceTag(1700881204u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Hidden list not found, creating new one.");
					}
					catch (ArgumentException)
					{
						ULS.SendTraceTag(1715037047u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Hidden list not found, creating new one.");
					}
				}
				catch (FormatException)
				{
					ULS.SendTraceTag(1684173876u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Web HIDDEN_LIST_ID not a guid.");
				}
			}
		}
		else
		{
			try
			{
				return rootWeb.Lists[value];
			}
			catch (SPException)
			{
				ULS.SendTraceTag(1701590897u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Hidden list not found, creating new one.");
			}
			catch (ArgumentException)
			{
				ULS.SendTraceTag(1715037048u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Hidden list not found, creating new one.");
			}
		}
		bool createdList = false;
		return TaxonomyFeatureReceiver.CreateHiddenList(rootWeb, out createdList);
	}

	internal static SPList GetLookupList(SPSite site)
	{
		bool catchAccessDeniedException = site.CatchAccessDeniedException;
		site.CatchAccessDeniedException = false;
		try
		{
			return GetLookupListHelper(site);
		}
		finally
		{
			site.CatchAccessDeniedException = catchAccessDeniedException;
		}
	}

	internal static void CheckAndRegisterTimerJob(SPWebApplication webApplication)
	{
		bool flag = false;
		foreach (SPJobDefinition jobDefinition in webApplication.JobDefinitions)
		{
			if (jobDefinition is UpdateHiddenListJobDefinition)
			{
				if (jobDefinition.LockType == SPJobLockType.Job)
				{
					flag = true;
				}
				else
				{
					jobDefinition.Delete();
				}
				break;
			}
		}
		if (!flag)
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				ULS.SendTraceTag(829978999u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Adding timer job to web application");
				UpdateHiddenListJobDefinition updateHiddenListJobDefinition = new UpdateHiddenListJobDefinition("UpdateHiddenListJobDefinition", webApplication, null, SPJobLockType.Job);
				updateHiddenListJobDefinition.Schedule = new SPHourlySchedule
				{
					BeginMinute = 0,
					EndMinute = 59
				};
				updateHiddenListJobDefinition.Update();
				ULS.SendTraceTag(829979000u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Added timer job to web application");
			});
		}
	}

	private void AppendChildrenTableData(TermStore termStore, StringBuilder sb, Term term, Guid filteredId, bool tickAll, bool isIncludeDescendants)
	{
		bool flag = true;
		int[] array;
		if (isIncludeDescendants)
		{
			array = GetWssIdsOfTerm(Site, SspId, TermSetId, term.Id, includeDescendants: true, 500);
		}
		else
		{
			List<int> itemIds = null;
			array = ((!TryGetWssIdsOfTerm(Site, termStore, TermSetId, term.Id, 100, out itemIds)) ? new int[0] : itemIds.ToArray());
		}
		string text = string.Empty;
		flag = true;
		int[] array2 = array;
		foreach (int num in array2)
		{
			if (flag)
			{
				flag = false;
			}
			else
			{
				text += ",";
			}
			text += num.ToString(CultureInfo.InvariantCulture);
		}
		sb.Append("<li>");
		sb.Append(text);
		sb.Append("</li>");
		sb.Append("<li>");
		sb.Append(term.Name);
		sb.Append("</li>");
		sb.Append("<li>");
		if (term.ChildTermIdList.Count > 0)
		{
			sb.Append(term.Id.ToString());
		}
		sb.Append("</li>");
		sb.Append("<li>");
		sb.Append((tickAll || filteredId == term.Id) ? "1" : string.Empty);
		sb.Append("</li>");
		sb.Append("<li>");
		sb.Append(term.Id.ToString());
		sb.Append("</li>");
	}

	internal static Dictionary<string, bool> GetTermStoreSupportedLangs(SPSite site)
	{
		Dictionary<string, bool> dictionary = new Dictionary<string, bool>();
		TaxonomySession taxonomySession;
		try
		{
			taxonomySession = new TaxonomySession(site);
		}
		catch (ArgumentException)
		{
			taxonomySession = null;
		}
		catch (SPException)
		{
			taxonomySession = null;
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(1647406967u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "There was an error fetching the term store.  Error was {0}", ex3.Message);
			taxonomySession = null;
		}
		if (taxonomySession != null)
		{
			foreach (TermStore termStore in taxonomySession.TermStores)
			{
				foreach (int language in termStore.Languages)
				{
					string key = language.ToString(CultureInfo.InvariantCulture);
					if (!dictionary.ContainsKey(key))
					{
						dictionary.Add(key, value: false);
					}
				}
			}
		}
		return dictionary;
	}

	private static bool IsListPublishingCatalog(SPList spList)
	{
		SPFolder rootFolder = spList.RootFolder;
		if (rootFolder.Properties.ContainsKey("IsPublishingCatalog"))
		{
			string text = (string)rootFolder.GetProperty("IsPublishingCatalog");
			if (text.Equals("true", StringComparison.OrdinalIgnoreCase))
			{
				return true;
			}
		}
		return false;
	}

	private static void ProcessCatalogList(SPList list, List<int> currentBatchOfIds, ref Dictionary<int, bool> alreadyUpdatedItems)
	{
		if (currentBatchOfIds == null || currentBatchOfIds.Count == 0)
		{
			ULS.SendTraceTag(1410396u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "No hidden list Ids to update for list {0} in web {1}.  Skipping catalog processing", list.Title, list.ParentWebUrl);
		}
		SPQuery sPQuery = new SPQuery();
		StringBuilder stringBuilder = new StringBuilder("<View Scope=\"RecursiveAll\"><Query><Where><In>");
		stringBuilder.Append("<FieldRef ID='{F3B0ADF9-C1A2-4b02-920D-943FBA4B3611}' LookupId='True'/><Values>");
		foreach (int currentBatchOfId in currentBatchOfIds)
		{
			stringBuilder.Append("<Value type='Lookup'>");
			stringBuilder.Append(currentBatchOfId.ToString(CultureInfo.InvariantCulture));
			stringBuilder.Append("</Value>");
		}
		stringBuilder.Append("</Values></In></Where></Query></View>");
		sPQuery.Query = stringBuilder.ToString();
		ULS.SendTraceTag(1410397u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Running item fetch query on catalog to find items to update for list {0} on web {1}.  Query text is {2}", list.Title, list.ParentWebUrl, sPQuery.Query);
		Dictionary<int, bool> localAlreadyUpdatedItems = alreadyUpdatedItems;
		List<int> itemIdsToAdd = new List<int>();
		ContentIterator contentIterator = new ContentIterator();
		contentIterator.ProcessListItems(list, sPQuery, delegate(SPListItem listItem)
		{
			if (!localAlreadyUpdatedItems.ContainsKey(listItem.ID))
			{
				itemIdsToAdd.Add(listItem.ID);
				ULS.SendTraceTag(1410398u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "System Updating list item id {0}.", listItem.ID);
				listItem.SystemUpdate();
			}
		}, delegate(SPListItem listItem, Exception err)
		{
			ULS.SendExceptionTag(1410399u, ULSCat.msoulscat_OSRV_Taxonomy, err, "Error updating listItem {0} in list {1} in web {2} during ProcessCatalogList.", listItem.ID, list.Title, list.ParentWebUrl);
			return false;
		});
		foreach (int item in itemIdsToAdd)
		{
			alreadyUpdatedItems[item] = true;
		}
	}

	private static void UpdateCatalogList(SPList list, List<int> listItemIdsForCatalogPush)
	{
		if (!list.Fields.Contains(new Guid("{F3B0ADF9-C1A2-4b02-920D-943FBA4B3611}")))
		{
			ULS.SendTraceTag(1410400u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Couldn't find taxonomy catch all column in list {0} in web {1}.  Skipping catalog update", list.Title, list.ParentWebUrl);
			return;
		}
		Dictionary<int, bool> alreadyUpdatedItems = new Dictionary<int, bool>();
		List<int> list2 = new List<int>();
		foreach (int item in listItemIdsForCatalogPush)
		{
			list2.Add(item);
			if (list2.Count > 50)
			{
				ULS.SendTraceTag(1410401u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.VerboseEx, "Batching catalog updates.");
				ProcessCatalogList(list, list2, ref alreadyUpdatedItems);
				list2.Clear();
			}
		}
		ULS.SendTraceTag(1410402u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.VerboseEx, "Processing remaining catalog updates.");
		if (list2.Count > 0)
		{
			ProcessCatalogList(list, list2, ref alreadyUpdatedItems);
		}
	}

	internal static void UpdateCatalogListItems(SPSite site, List<int> listItemIdsForCatalogPush)
	{
		ULS.SendTraceTag(1410403u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Updating Catalog List Items.");
		if (site == null || listItemIdsForCatalogPush.Count <= 0)
		{
			return;
		}
		if (site.Features[catalogPublishingFeatureId] != null)
		{
			SPList list = null;
			if (TryGetHiddenList(site, out list))
			{
				ULS.SendTraceTag(1410432u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.VerboseEx, "Iterating over each web in site for catalog push.");
				foreach (SPWeb allWeb in site.AllWebs)
				{
					using (allWeb)
					{
						try
						{
							ULS.SendTraceTag(1410433u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.VerboseEx, "Iterating over each list in web to find catalog.");
							foreach (SPList list2 in allWeb.Lists)
							{
								try
								{
									if (IsListPublishingCatalog(list2))
									{
										ULS.SendTraceTag(1410434u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Pushing taxonomy hierachy changes into catalog {0} in web {1}.", list2.Title, allWeb.Url);
										UpdateCatalogList(list2, listItemIdsForCatalogPush);
									}
									else
									{
										ULS.SendTraceTag(1410435u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.VerboseEx, "List {0} in web {1} is not a catalog.", list2.Title, allWeb.Url);
									}
								}
								catch (Exception ex)
								{
									ULS.SendExceptionTag(1410436u, ULSCat.msoulscat_OSRV_Taxonomy, ex, "Exception iterating over lists in UpdateCatalogListItems.");
								}
							}
						}
						catch (Exception ex2)
						{
							ULS.SendExceptionTag(1410437u, ULSCat.msoulscat_OSRV_Taxonomy, ex2, "Exception iterating over lists / webs in UpdateCatalogListItems.");
						}
					}
				}
			}
			else
			{
				ULS.SendTraceTag(1410438u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Can't find taxonomy hidden list in site {0} in UpdateCatalogListItems.", site.Url);
			}
		}
		ULS.SendTraceTag(1410439u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.VerboseEx, "Catalog feature not enabled on site collection, skipping catalog update.");
	}
}
