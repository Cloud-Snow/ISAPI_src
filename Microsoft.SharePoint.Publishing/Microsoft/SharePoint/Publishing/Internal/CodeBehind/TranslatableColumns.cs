using System;
using System.Collections;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Web.UI.WebControls;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class TranslatableColumns : BasePublishingPage
{
	protected const string StrValidation = "CollectionValidation";

	protected const string TranslatablePropertyKey = "Translatable";

	internal const string TranslateFieldName = "TranslateFields";

	protected Label translateColumnMessage;

	protected Button btnSave;

	protected SPWeb contextWeb;

	protected SPFieldCollection fields;

	protected string sourceUrl;

	protected ArrayList orderedFields;

	private XmlNode fieldSchema;

	private bool setAsDirty;

	protected XmlNode FieldSchema
	{
		get
		{
			if (fieldSchema == null)
			{
				Guid siteID = SPContext.Current.Site.ID;
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					using SPSite site = new SPSite(siteID);
					SPFolder translatablePropertyStorage = GetTranslatablePropertyStorage(site);
					XmlDocument xmlDocument = new XmlDocument();
					if (!translatablePropertyStorage.Properties.ContainsKey("TranslateFields"))
					{
						fieldSchema = xmlDocument.CreateElement("Fields");
					}
					else
					{
						string s = translatablePropertyStorage.Properties["TranslateFields"] as string;
						using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(s)))
						{
							xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
							xmlDocument.Load(xmlTextReader);
						}
						fieldSchema = xmlDocument.DocumentElement;
					}
				});
			}
			return fieldSchema;
		}
	}

	protected override bool RequireSiteAdministrator => true;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		contextWeb = SPControl.GetContextWeb(Context);
		fields = contextWeb.Fields;
		sourceUrl = "settings.aspx";
		orderedFields = UnsecuredLayoutsPageBase.SortFields(fields, contextWeb.Locale);
		if (!base.IsPostBack)
		{
			RenderValidationField();
		}
	}

	private void RenderValidationField()
	{
		SPPageContentManager.RegisterHiddenField(Page, "CollectionValidation", GetFieldCollectValidationCookie());
	}

	protected static bool IsFieldTranslatable(SPField fld)
	{
		bool result = true;
		if (fld.Hidden || fld.ReadOnlyField || fld.Group.Equals("_Hidden", StringComparison.OrdinalIgnoreCase))
		{
			result = false;
		}
		else
		{
			SPFieldType type = fld.Type;
			if (type == SPFieldType.Integer || type == SPFieldType.DateTime || type == SPFieldType.Boolean || type == SPFieldType.Number || type == SPFieldType.Currency || type == SPFieldType.Choice || type == SPFieldType.Lookup || type == SPFieldType.User)
			{
				result = false;
			}
		}
		return result;
	}

	public bool GetTranslatablePropertyValue(SPField fld)
	{
		CommonUtilities.ConfirmNotNull(fld, "fld");
		bool nonSchemaCustomProperty = GetNonSchemaCustomProperty(fld.Id.ToString());
		if (IsFieldTranslatable(fld))
		{
			return nonSchemaCustomProperty;
		}
		return false;
	}

	private bool GetNonSchemaCustomProperty(string fieldId)
	{
		XmlNode attributeNode = CommonUtilities.GetAttributeNode(FieldSchema, "Id", fieldId);
		if (attributeNode != null)
		{
			return true;
		}
		return false;
	}

	internal void SetNonSchemaCustomProperty()
	{
		string cachedSchema = FieldSchema.OuterXml;
		Guid siteID = SPContext.Current.Site.ID;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite site = new SPSite(siteID);
			SPFolder translatablePropertyStorage = GetTranslatablePropertyStorage(site);
			if (!translatablePropertyStorage.Properties.ContainsKey("TranslateFields"))
			{
				translatablePropertyStorage.Properties.Add("TranslateFields", cachedSchema);
			}
			else
			{
				translatablePropertyStorage.Properties["TranslateFields"] = cachedSchema;
			}
			translatablePropertyStorage.Update();
		});
	}

	private string GetFieldCollectValidationCookie()
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (SPField field in fields)
		{
			stringBuilder.Append(field.Id.ToString("N", CultureInfo.InvariantCulture));
		}
		return fields.Count.ToString(CultureInfo.InvariantCulture) + "-" + stringBuilder.ToString().GetHashCode().ToString(CultureInfo.InvariantCulture);
	}

	internal static SPFolder GetTranslatablePropertyStorage(SPSite site)
	{
		SPFolder sPFolder = null;
		using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(site);
		return variationSettings.GlobalRelationshipList.RootFolder;
	}

	private void SetTranslFieldValue(SPField fld, bool isTranslatable)
	{
		XmlNode xmlNode = FieldSchema;
		XmlNode attributeNode = CommonUtilities.GetAttributeNode(xmlNode, "Id", fld.Id.ToString());
		XmlAttribute xmlAttribute = null;
		if (attributeNode == null && isTranslatable)
		{
			attributeNode = xmlNode.OwnerDocument.CreateElement("Field");
			xmlAttribute = xmlNode.OwnerDocument.CreateAttribute("Id");
			attributeNode.Attributes.Append(xmlAttribute);
			xmlAttribute.Value = fld.Id.ToString();
			attributeNode.InnerText = fld.Title;
			xmlNode.AppendChild(attributeNode);
			setAsDirty = true;
		}
		else if (attributeNode != null && !isTranslatable)
		{
			xmlNode.RemoveChild(attributeNode);
			setAsDirty = true;
		}
	}

	protected void BtnSaveClick(object sender, EventArgs e)
	{
		if (!SPUtility.ValidateFormDigest())
		{
			throw new SPException(Resources.GetString("ErrorSecurityValidationFailed"));
		}
		string b = Page.Request.Form["CollectionValidation"];
		if (string.Equals(GetFieldCollectValidationCookie(), b))
		{
			string text = Page.Request.Form["TranslateColumns"];
			if (!string.IsNullOrEmpty(text))
			{
				string[] array = text.Split(',');
				for (int i = 0; i < array.Length; i = checked(i + 1))
				{
					bool flag = array[i] == "1";
					SPField sPField = (SPField)orderedFields[i];
					bool nonSchemaCustomProperty = GetNonSchemaCustomProperty(sPField.Id.ToString());
					if (flag != nonSchemaCustomProperty)
					{
						try
						{
							SetTranslFieldValue(sPField, flag);
						}
						catch (SPException ex)
						{
							ULS.SendTraceTag(942831924u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "TranslatableSettings: Could not Update Field Schema {0}: Exception {1}", sPField.Title, ex.Message);
						}
					}
				}
				if (setAsDirty)
				{
					SetNonSchemaCustomProperty();
					setAsDirty = false;
				}
			}
			SPUtility.Redirect(sourceUrl, SPRedirectFlags.RelativeToLayoutsPage | SPRedirectFlags.UseSource, Context);
		}
		else
		{
			translateColumnMessage.Text = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(Resources.GetString("ErrorSettingsPageConflict"));
			SPPageContentManager.RegisterStartupScript(Page, Page.GetType(), "ErrorScript", "ShowError();");
			RenderValidationField();
		}
	}

	protected override void OnUnload(EventArgs e)
	{
		base.OnUnload(e);
		if (setAsDirty)
		{
			SetNonSchemaCustomProperty();
			setAsDirty = false;
		}
	}
}
