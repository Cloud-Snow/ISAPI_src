using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy.Internal;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Taxonomy;

/// <summary>Represents a term field control.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class TaxonomyFieldControl : BaseFieldControl
{
	private string emptyValueDescriptionForTargetTemplate;

	private TaxonomyWebTaggingControl webTaggingUI;

	/// <returns>Returns <see cref="T:System.Object" />.</returns>
	public override object Value
	{
		get
		{
			if (base.ControlMode == SPControlMode.Display)
			{
				return null;
			}
			EnsureChildControls();
			TaxonomyField taxonomyField = Field as TaxonomyField;
			Validate();
			if (taxonomyField != null && base.IsValid)
			{
				if (taxonomyField.AllowMultipleValues)
				{
					TaxonomyFieldValueCollection taxonomyFieldValueCollection = new TaxonomyFieldValueCollection(Field);
					taxonomyFieldValueCollection.PopulateFromLabelGuidPairs(webTaggingUI.Text);
					return taxonomyFieldValueCollection;
				}
				TaxonomyFieldValue taxonomyFieldValue = new TaxonomyFieldValue(Field);
				taxonomyFieldValue.PopulateFromLabelGuidPair(webTaggingUI.Text);
				return taxonomyFieldValue;
			}
			return null;
		}
		set
		{
			if (base.ControlMode == SPControlMode.Display)
			{
				return;
			}
			EnsureChildControls();
			if (Field is TaxonomyField taxonomyField)
			{
				if (taxonomyField.AllowMultipleValues)
				{
					if (!(value is TaxonomyFieldValueCollection taxonomyFieldValueCollection))
					{
						throw new ArgumentException(Resources.GetString("NotMultipleValueType"));
					}
					if (taxonomyField.IsKeyword && taxonomyFieldValueCollection.Count == 0 && base.Fields.ContainsField("Keywords") && base.Item["Keywords"] != null)
					{
						Hashtable emmKeywordsFromWssKeywords = TaxonomyItemEventReceiver.GetEmmKeywordsFromWssKeywords(base.Item["Keywords"] as string, taxonomyField, Web.Site);
						StringBuilder stringBuilder = new StringBuilder();
						bool flag = true;
						foreach (object value3 in emmKeywordsFromWssKeywords.Values)
						{
							string value2 = value3 as string;
							if (!string.IsNullOrEmpty(value2))
							{
								if (flag)
								{
									flag = false;
								}
								else
								{
									stringBuilder.Append(';');
								}
								stringBuilder.Append(value2);
							}
						}
						webTaggingUI.Text = stringBuilder.ToString();
					}
					else
					{
						webTaggingUI.Text = GetMultipleValueText(taxonomyFieldValueCollection);
					}
				}
				else
				{
					if (!(value is TaxonomyFieldValue taxonomyFieldValue))
					{
						throw new ArgumentException(Resources.GetString("NotSingleValueType"));
					}
					webTaggingUI.Text = taxonomyFieldValue.ToString();
				}
				return;
			}
			throw new MissingMemberException(Resources.GetString("TaxonomyFieldNull"));
		}
	}

	public string EmptyValueDescriptionForTargetTemplate
	{
		get
		{
			return emptyValueDescriptionForTargetTemplate;
		}
		set
		{
			emptyValueDescriptionForTargetTemplate = value;
		}
	}

	public TaxonomyFieldControl()
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Validate()
	{
		if (base.ControlMode == SPControlMode.Display)
		{
			return;
		}
		base.Validate();
		if (Field == null)
		{
			return;
		}
		if (Field.Required && Field is TaxonomyField && string.IsNullOrEmpty(webTaggingUI.Text))
		{
			base.IsValid = false;
			base.ErrorMessage = SPResource.GetString("MissingRequiredField");
			return;
		}
		base.IsValid = webTaggingUI.Validate(out var reason);
		if (!base.IsValid)
		{
			base.ErrorMessage = reason;
		}
	}

	public override void UpdateFieldValueInItem()
	{
		base.UpdateFieldValueInItem();
		if (!Visible)
		{
			return;
		}
		if (Field is TaxonomyField taxonomyField)
		{
			EventHandler eventHandler = null;
			string x = string.Empty;
			if (Parent is FormField)
			{
				eventHandler = ((FormField)Parent).ValueChangedHandler;
				if (base.Item["ID"] != null)
				{
					x = base.Item["ID"].ToString();
				}
			}
			if (taxonomyField.AllowMultipleValues)
			{
				if (base.Item[Field.InternalName] is TaxonomyFieldValueCollection taxCollection)
				{
					string internalName = base.Item.Fields[taxonomyField.TextField].InternalName;
					string multipleValueText = GetMultipleValueText(taxCollection);
					base.Item[internalName] = multipleValueText;
					eventHandler?.Invoke(new Triplet(base.ControlMode, internalName, new Pair(x, multipleValueText)), EventArgs.Empty);
				}
				if (taxonomyField.IsKeyword)
				{
					base.Item[taxonomyField.InternalName] = ";#";
					eventHandler?.Invoke(new Triplet(base.ControlMode, taxonomyField.InternalName, new Pair(x, ";#")), EventArgs.Empty);
				}
			}
			else if (base.Item[Field.InternalName] is TaxonomyFieldValue taxonomyFieldValue)
			{
				string internalName2 = base.Item.Fields[taxonomyField.TextField].InternalName;
				if (string.IsNullOrEmpty(taxonomyFieldValue.TermGuid))
				{
					base.Item[internalName2] = string.Empty;
					eventHandler?.Invoke(new Triplet(base.ControlMode, internalName2, new Pair(x, string.Empty)), EventArgs.Empty);
				}
				else
				{
					base.Item[base.Item.Fields[taxonomyField.TextField].InternalName] = taxonomyFieldValue.Label + TaxonomyField.TaxonomyGuidLabelDelimiter + taxonomyFieldValue.TermGuid;
					eventHandler?.Invoke(new Triplet(base.ControlMode, internalName2, new Pair(x, taxonomyFieldValue.Label + TaxonomyField.TaxonomyGuidLabelDelimiter + taxonomyFieldValue.TermGuid)), EventArgs.Empty);
				}
			}
			return;
		}
		throw new MissingMemberException(Resources.GetString("TaxonomyFieldNull"));
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	/// <param name="taxCollection"></param>
	public static string GetMultipleValueText(TaxonomyFieldValueCollection taxCollection)
	{
		CommonUtilities.ConfirmNotNull(taxCollection, "taxCollection");
		StringBuilder stringBuilder = new StringBuilder();
		bool flag = true;
		foreach (TaxonomyFieldValue item in taxCollection)
		{
			if (flag)
			{
				flag = false;
			}
			else
			{
				stringBuilder.Append(';');
			}
			stringBuilder.Append(item.Label);
			stringBuilder.Append('|');
			stringBuilder.Append(item.TermGuid);
		}
		return stringBuilder.ToString();
	}

	public static TaxonomyFieldValueCollection GetTaxonomyCollection(string text)
	{
		TaxonomyFieldValueCollection taxonomyFieldValueCollection = new TaxonomyFieldValueCollection(string.Empty);
		taxonomyFieldValueCollection.PopulateFromLabelGuidPairs(text);
		return taxonomyFieldValueCollection;
	}

	public static TaxonomyFieldValue GetTaxonomyValue(string text)
	{
		TaxonomyFieldValue taxonomyFieldValue = null;
		if (!string.IsNullOrEmpty(text))
		{
			taxonomyFieldValue = new TaxonomyFieldValue(null, throwException: false);
			taxonomyFieldValue.PopulateFromLabelGuidPair(text);
		}
		return taxonomyFieldValue;
	}

	[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	protected override void RenderFieldForDisplay(HtmlTextWriter output)
	{
		CommonUtilities.ConfirmNotNull(output, "output");
		if (Field is TaxonomyField taxonomyField && !string.IsNullOrEmpty(taxonomyField.TargetTemplate))
		{
			output.Write("<div>");
			bool flag = true;
			string text = null;
			if (!taxonomyField.IsKeyword)
			{
				try
				{
					object obj = ListItem[taxonomyField.TextField];
					if (obj != null)
					{
						string text2 = obj.ToString();
						if (text2.Length != 0)
						{
							string[] array = text2.Split(TaxonomyField.TaxonomyMultipleTermDelimiter);
							Dictionary<Guid, string> dictionary = new Dictionary<Guid, string>();
							string[] array2 = array;
							foreach (string text3 in array2)
							{
								string[] array3 = text3.Split(TaxonomyField.TaxonomyGuidLabelDelimiter);
								dictionary[new Guid(array3[1])] = array3[0];
							}
							TaxonomySession taxonomySession = new TaxonomySession(Web.Site);
							if (taxonomySession != null)
							{
								TermStore termStore = taxonomySession.TermStores[taxonomyField.SspId];
								if (termStore != null)
								{
									Dictionary<Guid, List<Guid>> dictionary2 = new Dictionary<Guid, List<Guid>>();
									List<Guid> list = new List<Guid>();
									foreach (Guid key in dictionary.Keys)
									{
										list.Add(key);
									}
									dictionary2[taxonomyField.TermSetId] = list;
									List<TermCollection> terms = termStore.GetTerms(dictionary2);
									foreach (Term item in terms[0])
									{
										if (item != null)
										{
											dictionary[item.Id] = item.Name;
										}
									}
								}
							}
							StringBuilder stringBuilder = new StringBuilder();
							bool flag2 = true;
							foreach (KeyValuePair<Guid, string> item2 in dictionary)
							{
								if (!flag2)
								{
									stringBuilder.Append(TaxonomyField.TaxonomyMultipleTermDelimiter);
								}
								else
								{
									flag2 = false;
								}
								stringBuilder.Append(item2.Value);
								stringBuilder.Append(TaxonomyField.TaxonomyGuidLabelDelimiter);
								stringBuilder.Append(item2.Key);
							}
							text = stringBuilder.ToString();
						}
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1717777266u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Error while trying to render taxonomy field on page.  Error was: {0}", ex.ToString());
				}
			}
			if (taxonomyField.AllowMultipleValues)
			{
				TaxonomyFieldValueCollection taxonomyFieldValueCollection = null;
				taxonomyFieldValueCollection = ((text == null) ? (ItemFieldValue as TaxonomyFieldValueCollection) : GetTaxonomyCollection(text));
				if (taxonomyFieldValueCollection != null)
				{
					foreach (TaxonomyFieldValue item3 in taxonomyFieldValueCollection)
					{
						OutputTargetUrlTemplateValue(taxonomyField.TargetTemplate, item3, flag, output);
						flag = false;
					}
				}
			}
			else
			{
				TaxonomyFieldValue taxonomyFieldValue = null;
				taxonomyFieldValue = ((text == null) ? (ItemFieldValue as TaxonomyFieldValue) : GetTaxonomyValue(text));
				if (taxonomyFieldValue != null)
				{
					OutputTargetUrlTemplateValue(taxonomyField.TargetTemplate, taxonomyFieldValue, flag, output);
					flag = false;
				}
			}
			if (flag && !string.IsNullOrEmpty(EmptyValueDescriptionForTargetTemplate))
			{
				output.Write("<span>");
				output.Write(SPHttpUtility.HtmlEncode(EmptyValueDescriptionForTargetTemplate));
				output.Write("</span>");
			}
			output.Write("</div>");
		}
		else
		{
			base.RenderFieldForDisplay(output);
		}
	}

	private void OutputTargetUrlTemplateValue(string webRelativeUrl, TaxonomyFieldValue taxValue, bool first, HtmlTextWriter output)
	{
		if (!first)
		{
			output.Write("<br />");
		}
		Uri uri = new Uri(Web.Url + "/" + webRelativeUrl);
		output.Write("<a href=\"" + uri.AbsoluteUri);
		if (webRelativeUrl.Contains("?"))
		{
			output.Write("&");
		}
		else
		{
			output.Write("?");
		}
		SPHttpUtility.UrlKeyValueEncode("FieldName", Field.InternalName, output);
		output.Write("&");
		SPHttpUtility.UrlKeyValueEncode("FieldValue", taxValue.TermGuid, output);
		output.Write("&");
		SPHttpUtility.UrlKeyValueEncode("ListId", base.ListId.ToString(), output);
		output.Write("\">" + SPHttpUtility.HtmlEncode(taxValue.Label) + "</a>");
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (Field is TaxonomyField taxonomyField && !string.IsNullOrEmpty(taxonomyField.TargetTemplate))
		{
			CssRegistration.Register(SPUtility.GetServerRelativeUrlFromPrefixedUrl("~sitecollection" + CommonUtilities.LayoutsVersionUrl + CultureInfo.CurrentUICulture.LCID.ToString(CultureInfo.InvariantCulture) + "/styles/layouts.css"));
		}
	}

	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		if (base.ControlMode != SPControlMode.Display && Field is TaxonomyField taxField)
		{
			webTaggingUI = new TaxonomyWebTaggingControl();
			webTaggingUI.ScopeToField(taxField);
			Controls.Add(webTaggingUI);
		}
	}
}
