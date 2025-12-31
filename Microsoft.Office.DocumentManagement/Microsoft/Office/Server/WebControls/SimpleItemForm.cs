using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Web;
using System.Xml;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.DocumentManagement.MetadataNavigation;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.WebControls;

public class SimpleItemForm : FormComponent
{
	private const string FieldsBeginTag = "<Fields>";

	private const string FieldsEndTag = "</Fields>";

	private const string FieldsEmptyXml = "<Fields></Fields>";

	private const string FieldAttributeNameActualFieldType = "ActualFieldType";

	private string fieldCollectionXml = "<Fields></Fields>";

	private SPFieldCollection simpleItemFieldCollection;

	private SPSimpleItem currentSimpleItem;

	private XmlDocument fieldCollectionSchema;

	internal SPFieldCollection SimpleItemFieldCollection
	{
		get
		{
			return simpleItemFieldCollection;
		}
		set
		{
			simpleItemFieldCollection = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string FieldCollectionXml
	{
		get
		{
			if (simpleItemFieldCollection == null)
			{
				return "<Fields></Fields>";
			}
			return simpleItemFieldCollection.SchemaXml;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				fieldCollectionXml = "<Fields></Fields>";
			}
			else
			{
				fieldCollectionXml = value;
			}
		}
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.Server.WebControls.SimpleItemForm" /> object.</summary>
	public SimpleItemForm()
	{
		base.TemplateOverride = TemplateOverride.Template;
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.Server.WebControls.SimpleItemForm" /> object for the specified <see cref="T:Microsoft.SharePoint.SPWeb" /> object.</summary>
	/// <param name="web"></param>
	public SimpleItemForm(SPWeb web)
		: this()
	{
		simpleItemFieldCollection = new SPFieldCollection(web, "<Fields></Fields>");
	}

	/// <returns>Returns 
	/// <see cref="T:Microsoft.SharePoint.SPFieldCollection" />
	/// .</returns>
	/// <param name="collectionOfFields"></param>
	public SPFieldCollection CreateSimpleItemFieldsSchema(ICollection<SPField> collectionOfFields)
	{
		BuildFieldsCollection(collectionOfFields);
		EnsureChildControls();
		return SimpleItemFieldCollection;
	}

	protected override void CreateChildControls()
	{
		ID = "SimpleItemForm";
		base.ItemContext = CreateSimpleItemContext();
		base.ControlMode = SPControlMode.Edit;
		KeyFiltersFormIterator keyFiltersFormIterator = new KeyFiltersFormIterator();
		if (base.AlternateTemplate == null)
		{
			keyFiltersFormIterator.TemplateName = "TwoRowFieldIterator";
		}
		else
		{
			keyFiltersFormIterator.Template = base.AlternateTemplate;
		}
		Controls.Add(keyFiltersFormIterator);
		int count = keyFiltersFormIterator.Controls.Count;
		ULS.SendTraceTag(943023459u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "KeyFilters form iterator Controls[{0}] FormContext field controls[{1}]", count.ToString(CultureInfo.InvariantCulture), base.ItemContext.FormContext.FieldControlCollection.Count.ToString(CultureInfo.InvariantCulture));
	}

	private SPContext CreateSimpleItemContext()
	{
		object[] itemData = new object[simpleItemFieldCollection.Count];
		currentSimpleItem = new SPSimpleItem(simpleItemFieldCollection, itemData);
		SPContext context = SPContext.GetContext(HttpContext.Current, currentSimpleItem, MetadataNavigationContext.Current.Web);
		context.FormContext.FormMode = SPControlMode.Edit;
		return context;
	}

	private void BuildFieldsCollection(ICollection<SPField> collectionOfFields)
	{
		fieldCollectionSchema = new XmlDocument();
		XmlElement xmlElement = fieldCollectionSchema.CreateElement("Fields");
		fieldCollectionSchema.AppendChild(xmlElement);
		foreach (SPField collectionOfField in collectionOfFields)
		{
			XmlElement xmlElementFromFieldSchema = GetXmlElementFromFieldSchema(collectionOfField);
			XmlNode newChild = xmlElementFromFieldSchema;
			ModifyFieldSchemaBase(xmlElementFromFieldSchema, collectionOfField);
			if (SPFieldType.MultiChoice == collectionOfField.Type || SPFieldType.Choice == collectionOfField.Type)
			{
				xmlElementFromFieldSchema.SetAttribute("Type", "Choice");
				xmlElementFromFieldSchema.SetAttribute("Format", "Dropdown");
			}
			else if (SPFieldType.DateTime == collectionOfField.Type)
			{
				xmlElementFromFieldSchema.SetAttribute("Format", "DateOnly");
			}
			else if (SPFieldType.Boolean == collectionOfField.Type)
			{
				newChild = CreateFieldSchemaBoolean(collectionOfField);
			}
			else if (SPFieldType.ContentTypeId == collectionOfField.Type)
			{
				newChild = CreateFieldSchemaContentTypeId(collectionOfField);
			}
			else if (collectionOfField is TaxonomyField)
			{
				newChild = ModifyFieldSchemaTaxonomy(xmlElementFromFieldSchema, collectionOfField);
			}
			else if (SPFieldType.User == collectionOfField.Type)
			{
				xmlElementFromFieldSchema.SetAttribute("Type", "User");
				xmlElementFromFieldSchema.SetAttribute("Description", "");
			}
			xmlElement.AppendChild(newChild);
		}
		fieldCollectionXml = fieldCollectionSchema.OuterXml;
		ULS.SendTraceTag(959869490u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "<!-- Constructing the SPFieldCollection for the Key Filters form with this modified schema XML -->{0}", fieldCollectionXml);
		simpleItemFieldCollection = new SPFieldCollection(SPContext.Current.Web, fieldCollectionXml);
	}

	private XmlElement GetXmlElementFromFieldSchema(SPField field)
	{
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(field.SchemaXml)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		return fieldCollectionSchema.ImportNode(xmlDocument.DocumentElement, deep: true) as XmlElement;
	}

	private static void ModifyFieldSchemaBase(XmlElement fieldSchema, SPField field)
	{
		fieldSchema.SetAttribute("Required", "FALSE");
		fieldSchema.SetAttribute("Mult", "FALSE");
		fieldSchema.SetAttribute("ReadOnly", "FALSE");
		fieldSchema.SetAttribute("FillInChoice", "FALSE");
		fieldSchema.SetAttribute("DisplayName", field.Title);
	}

	private XmlElement CreateChoiceFieldXml(SPField field, ICollection<string> choices, string actualFieldType, string displayName)
	{
		XmlElement xmlElement = fieldCollectionSchema.CreateElement("Field");
		xmlElement.SetAttribute("Type", "Choice");
		xmlElement.SetAttribute("DisplayName", (displayName == null) ? field.Title : displayName);
		xmlElement.SetAttribute("Required", "FALSE");
		xmlElement.SetAttribute("Indexed", "FALSE");
		xmlElement.SetAttribute("Format", "Dropdown");
		xmlElement.SetAttribute("FillInChoice", "FALSE");
		xmlElement.SetAttribute("ID", field.Id.ToString());
		xmlElement.SetAttribute("Name", field.InternalName);
		xmlElement.SetAttribute("ActualFieldType", actualFieldType);
		XmlElement xmlElement2 = fieldCollectionSchema.CreateElement("CHOICES");
		foreach (string choice in choices)
		{
			XmlElement xmlElement3 = fieldCollectionSchema.CreateElement("CHOICE");
			xmlElement3.AppendChild(fieldCollectionSchema.CreateTextNode(choice));
			xmlElement2.AppendChild(xmlElement3);
		}
		xmlElement.AppendChild(xmlElement2);
		return xmlElement;
	}

	private XmlElement CreateChoiceFieldXml(SPField field, ICollection<string> choices, string actualFieldType)
	{
		return CreateChoiceFieldXml(field, choices, actualFieldType, null);
	}

	private XmlElement CreateFieldSchemaContentTypeId(SPField field)
	{
		SPList parentList = field.ParentList;
		List<string> list = new List<string>();
		foreach (SPContentType contentType in parentList.ContentTypes)
		{
			list.Add(contentType.Name);
		}
		string title = parentList.Fields[SPBuiltInFieldId.ContentType].Title;
		return CreateChoiceFieldXml(field, list, SPFieldType.ContentTypeId.ToString(), title);
	}

	private XmlNode ModifyFieldSchemaTaxonomy(XmlElement schema, SPField field)
	{
		TaxonomyField taxonomyField = field as TaxonomyField;
		schema.SetAttribute("Type", "TaxonomyFieldTypeMulti");
		schema.SetAttribute("Mult", "TRUE");
		XmlNodeList xmlNodeList = schema.SelectNodes("Customization/ArrayOfProperty/Property[Name='Open']/Value");
		foreach (XmlNode item in xmlNodeList)
		{
			item.InnerText = "false";
		}
		if (taxonomyField != null && taxonomyField.IsKeyword)
		{
			schema.SetAttribute("DisplayName", DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.KeyFiltersKeywordsCatchAll_AllTags, CultureInfo.CurrentUICulture));
		}
		XmlDocumentFragment xmlDocumentFragment = fieldCollectionSchema.CreateDocumentFragment();
		xmlDocumentFragment.AppendChild(schema);
		xmlDocumentFragment.AppendChild(GetXmlElementFromFieldSchema(field.ParentList.Fields[taxonomyField.TextField]));
		return xmlDocumentFragment;
	}

	private XmlElement CreateFieldSchemaBoolean(SPField field)
	{
		return CreateChoiceFieldXml(field, new string[2]
		{
			SPResource.GetString(CultureInfo.CurrentUICulture, "YesNoFieldYes", null),
			SPResource.GetString(CultureInfo.CurrentUICulture, "YesNoFieldNo", null)
		}, SPFieldType.Boolean.ToString());
	}

	internal static bool IsFieldTypeRangeCapable(SPFieldType fieldTypeToCheck)
	{
		if (SPFieldType.DateTime != fieldTypeToCheck && SPFieldType.Number != fieldTypeToCheck && SPFieldType.Currency != fieldTypeToCheck)
		{
			return SPFieldType.Integer == fieldTypeToCheck;
		}
		return true;
	}
}
