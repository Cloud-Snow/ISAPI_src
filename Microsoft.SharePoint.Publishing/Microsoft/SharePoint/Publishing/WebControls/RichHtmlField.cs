using System;
using System.ComponentModel;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Fields;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Represents a field control used to edit data in the HtmlField type fields.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class RichHtmlField : BaseRichField
{
	internal class RcaUpdateContext : LongRunningOperationJob
	{
		public string webUrl;

		public SPUserToken userToken;

		public int listItemId;

		private void SetErrorState(Exception ex)
		{
			base.WaitMessage = string.Empty;
			SetError(ex);
			base.RedirectWhenFinished = false;
			base.StatusDescription = SPHttpUtility.HtmlEncode(ex.Message);
		}

		private void SetErrorState(DocumentToPublishingPageConversionException ex)
		{
			base.WaitMessage = string.Empty;
			SetError(ex);
			base.RedirectWhenFinished = false;
			base.StatusDescription = SPHttpUtility.HtmlEncode(ex.Message) + "<br />" + SPHttpUtility.NoEncode(ex.TransformWarnings) + "<br />" + SPHttpUtility.HtmlEncode(Resources.GetString("CreatePageFromDocPartialFailureSuffix"));
		}

		public override void DoWork()
		{
			using SPSite sPSite = new SPSite(webUrl, userToken);
			using SPWeb web = sPSite.OpenWeb();
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
			PublishingPage publishingPage = publishingWeb.GetPublishingPage(listItemId);
			try
			{
				publishingPage.UpdateContentFromSourceDocument(PageConversionPriority.Immediately);
			}
			catch (ArgumentException errorState)
			{
				SetErrorState(errorState);
			}
			catch (SPException errorState2)
			{
				SetErrorState(errorState2);
			}
			catch (DocumentToPublishingPageConversionException errorState3)
			{
				SetErrorState(errorState3);
			}
		}
	}

	private HtmlEditor mylclHtmlEditor;

	private SPPreviewValueSize previewValueSize = SPPreviewValueSize.Large;

	private string mylclMinimumEditHeight;

	private bool? mylclHasInitialFocus;

	private bool mylclAllowHtmlSourceEditing = true;

	private bool allowFontCustomColors = true;

	private bool allowInsert = true;

	private bool allowFontThemeColors = true;

	private bool allowFontStandardColors = true;

	private bool allowFontColorsMenu = true;

	private bool allowStyles = true;

	private bool allowTableStyles = true;

	private bool allowImageStyles = true;

	private bool allowFontStandardSizes = true;

	private bool allowFontSizesMenu = true;

	private bool allowStandardFonts = true;

	private bool allowThemeFonts = true;

	private bool allowFontsMenu = true;

	private bool allowParagraphFormatting = true;

	private bool allowImageFormatting = true;

	private bool allowImagePositioning = true;

	private bool useInlineStyle;

	private bool mylclEnableExtensions = true;

	private Color mylclEditorBackgroundColor = Color.Empty;

	private string mylclEditorPrefixStyleSheet = "ms-rte";

	private string mylclEditorStyleSheet;

	private bool mylclPopupEditorMode;

	private string validatedHtml = string.Empty;

	private string reusableContentHeader = string.Empty;

	private string mylclEditorEvaluatedStyleSheet;

	private bool forceDisallowReusableContent;

	private bool mylclDisableBasicFormattingButtons;

	private bool mylclAllowDragDrop = true;

	private string mylclDefaultAssetImageLocation;

	private bool mylclDisableCustomStyles;

	/// <summary>Gets the HtmlEditor control used in ControlMode.Edit that allows users to edit the content of this control.</summary>
	protected virtual HtmlEditor ChildHtmlEditor
	{
		get
		{
			EnsureChildControls();
			EnsureChildControls();
			if (mylclHtmlEditor == null)
			{
				mylclHtmlEditor = new HtmlEditor();
				mylclHtmlEditor.ID = "DefaultDataHolderHtmlEditorControl";
				mylclHtmlEditor.Field = this;
				Controls.Add(mylclHtmlEditor);
			}
			return mylclHtmlEditor;
		}
	}

	public override string V4RTEClientId => ChildHtmlEditor.V4RTEClientId;

	public override HtmlInputHidden HiddenInput => ChildHtmlEditor.HiddenInput;

	/// <summary>Gets or sets the current HTML value in the edit control of the field control.</summary>
	public virtual string Html
	{
		get
		{
			return ChildHtmlEditor.Html;
		}
		set
		{
			SetInternalHtml(value, encodeForEdit: true);
		}
	}

	public override string Text
	{
		get
		{
			return Html;
		}
		set
		{
			Html = value;
		}
	}

	/// <summary>Gets the default template name for this control.</summary>
	protected override string DefaultTemplateName => "RichHtmlField";

	/// <summary>Gets or sets the size of the preview value that is used for this field.</summary>
	public SPPreviewValueSize PreviewValueSize
	{
		get
		{
			return previewValueSize;
		}
		set
		{
			previewValueSize = value;
		}
	}

	public override object ItemFieldValue
	{
		get
		{
			object obj = base.ItemFieldValue;
			SPWeb web = Web;
			if (web != null && obj is string html)
			{
				obj = TaxonomyNavUrlFixup.DecodeFixupUrlsInHtml(web.Site, html);
			}
			return obj;
		}
		set
		{
			object obj = value;
			SPWeb web = Web;
			if (web != null && obj is string html)
			{
				obj = TaxonomyNavUrlFixup.EncodeFixupUrlsInHtml(web.Site, html);
			}
			base.ItemFieldValue = obj;
		}
	}

	[Browsable(true)]
	[DefaultValue(null)]
	public string MinimumEditHeight
	{
		get
		{
			return mylclMinimumEditHeight;
		}
		set
		{
			mylclMinimumEditHeight = value;
		}
	}

	[Browsable(true)]
	[DefaultValue(null)]
	public bool? HasInitialFocus
	{
		get
		{
			return mylclHasInitialFocus;
		}
		set
		{
			mylclHasInitialFocus = value;
		}
	}

	/// <summary>Determines whether you can switch the HtmlEditor object into a mode where the HTML can be edited directly.</summary>
	[Browsable(true)]
	[DefaultValue(true)]
	public bool AllowHtmlSourceEditing
	{
		get
		{
			return mylclAllowHtmlSourceEditing;
		}
		set
		{
			mylclAllowHtmlSourceEditing = value;
		}
	}

	[Browsable(true)]
	[DefaultValue(true)]
	public bool AllowFontCustomColors
	{
		get
		{
			return allowFontCustomColors;
		}
		set
		{
			allowFontCustomColors = value;
		}
	}

	[Browsable(true)]
	[DefaultValue(true)]
	public bool AllowInsert
	{
		get
		{
			return allowInsert;
		}
		set
		{
			allowInsert = value;
		}
	}

	[Browsable(true)]
	[DefaultValue(true)]
	public bool AllowFontThemeColors
	{
		get
		{
			return allowFontThemeColors;
		}
		set
		{
			allowFontThemeColors = value;
		}
	}

	[Browsable(true)]
	[DefaultValue(true)]
	public bool AllowFontStandardColors
	{
		get
		{
			return allowFontStandardColors;
		}
		set
		{
			allowFontStandardColors = value;
		}
	}

	[Browsable(true)]
	[DefaultValue(true)]
	public bool AllowFontColorsMenu
	{
		get
		{
			if (!AllowFontStandardColors && !AllowFontThemeColors && !AllowFontCustomColors)
			{
				return false;
			}
			return allowFontColorsMenu;
		}
		set
		{
			allowFontColorsMenu = value;
		}
	}

	[Browsable(true)]
	[DefaultValue(true)]
	public bool AllowStyles
	{
		get
		{
			return allowStyles;
		}
		set
		{
			allowStyles = value;
		}
	}

	[Browsable(true)]
	[DefaultValue(true)]
	public bool AllowTableStyles
	{
		get
		{
			return allowTableStyles;
		}
		set
		{
			allowTableStyles = value;
		}
	}

	[Browsable(true)]
	[DefaultValue(true)]
	public bool AllowImageStyles
	{
		get
		{
			return allowImageStyles;
		}
		set
		{
			allowImageStyles = value;
		}
	}

	[Browsable(true)]
	[DefaultValue(true)]
	public bool AllowFontStandardSizes
	{
		get
		{
			return allowFontStandardSizes;
		}
		set
		{
			allowFontStandardSizes = value;
		}
	}

	[Browsable(true)]
	[DefaultValue(true)]
	public bool AllowFontSizesMenu
	{
		get
		{
			return allowFontSizesMenu;
		}
		set
		{
			allowFontSizesMenu = value;
		}
	}

	[Browsable(true)]
	[DefaultValue(true)]
	public bool AllowStandardFonts
	{
		get
		{
			return allowStandardFonts;
		}
		set
		{
			allowStandardFonts = value;
		}
	}

	[Browsable(true)]
	[DefaultValue(true)]
	public bool AllowThemeFonts
	{
		get
		{
			return allowThemeFonts;
		}
		set
		{
			allowThemeFonts = value;
		}
	}

	[Browsable(true)]
	[DefaultValue(true)]
	public bool AllowFontsMenu
	{
		get
		{
			if (!AllowStandardFonts && !AllowThemeFonts)
			{
				return false;
			}
			return allowFontsMenu;
		}
		set
		{
			allowFontsMenu = value;
		}
	}

	[Browsable(true)]
	[DefaultValue(true)]
	public bool AllowParagraphFormatting
	{
		get
		{
			return allowParagraphFormatting;
		}
		set
		{
			allowParagraphFormatting = value;
		}
	}

	[Browsable(true)]
	[DefaultValue(true)]
	public bool AllowImageFormatting
	{
		get
		{
			return allowImageFormatting;
		}
		set
		{
			allowImageFormatting = value;
		}
	}

	[Browsable(true)]
	[DefaultValue(true)]
	public bool AllowImagePositioning
	{
		get
		{
			return allowImagePositioning;
		}
		set
		{
			allowImagePositioning = value;
		}
	}

	[Browsable(true)]
	[DefaultValue(false)]
	public bool UseInlineStyle
	{
		get
		{
			return useInlineStyle;
		}
		set
		{
			useInlineStyle = value;
		}
	}

	/// <summary>Gets or sets a value that indicates whether extensions are enabled for this RichHtmlField object.  </summary>
	/// <returns>If set to false, this property disables user-defined extensions to the HTML Editor, such as extra toolbar buttons and callbacks for the OK button.</returns>
	[Browsable(true)]
	[DefaultValue(true)]
	public bool EnableExtensions
	{
		get
		{
			return mylclEnableExtensions;
		}
		set
		{
			mylclEnableExtensions = value;
		}
	}

	/// <summary>Gets or sets the HTML Editor control's editing mode background color.</summary>
	[Browsable(true)]
	[DefaultValue(typeof(Color), "")]
	public Color EditorBackgroundColor
	{
		get
		{
			return mylclEditorBackgroundColor;
		}
		set
		{
			mylclEditorBackgroundColor = value;
		}
	}

	/// <summary>Gets or sets the HtmlEditor style sheet prefix.</summary>
	[Browsable(true)]
	[DefaultValue(typeof(string), "ms-rte")]
	public string PrefixStyleSheet
	{
		get
		{
			return mylclEditorPrefixStyleSheet;
		}
		set
		{
			mylclEditorPrefixStyleSheet = value;
		}
	}

	[Browsable(true)]
	public string StyleSheet
	{
		get
		{
			return mylclEditorStyleSheet;
		}
		set
		{
			mylclEditorStyleSheet = value;
			mylclEditorEvaluatedStyleSheet = null;
		}
	}

	/// <summary>Gets or sets a flag that determines whether to use the editor inline or open it in a pop-up window.</summary>
	/// <returns>A flag that determines whether to use the editor inline or open it in a pop-up window.</returns>
	[Browsable(true)]
	[DefaultValue(false)]
	public bool PopupEditorMode
	{
		get
		{
			return mylclPopupEditorMode;
		}
		set
		{
			mylclPopupEditorMode = value;
		}
	}

	internal string ValidatedHtml
	{
		get
		{
			return validatedHtml;
		}
		set
		{
			validatedHtml = value;
		}
	}

	private bool ValueHasChanged
	{
		get
		{
			string text = (ItemFieldValue as string) ?? string.Empty;
			string value = (Value as string) ?? string.Empty;
			return !text.Equals(value, StringComparison.CurrentCulture);
		}
	}

	internal string EvaluatedStyleSheet
	{
		get
		{
			if (mylclEditorEvaluatedStyleSheet == null)
			{
				string text = StyleSheet;
				if (text == null && SPUtility.ContextCompatibilityLevel < 15)
				{
					text = "~sitecollection/Style Library/~language/Themable/Core Styles/controls.css";
				}
				if (text != null)
				{
					mylclEditorEvaluatedStyleSheet = SPUrlExpressionBuilder.EvaluateUrlExpression(text) as string;
				}
				mylclEditorEvaluatedStyleSheet = mylclEditorEvaluatedStyleSheet ?? string.Empty;
			}
			return mylclEditorEvaluatedStyleSheet;
		}
	}

	/// <summary>Gets the expected class of the child control used in Edit mode with this field control.</summary>
	protected override Type ExpectedEditControlClassType => typeof(HtmlEditor);

	/// <summary>Gets the expected derived class of the SPField object in the SPListItem object for the FieldName object.</summary>
	protected override Type ExpectedSPFieldClassType => typeof(HtmlField);

	/// <summary>Current string value of the HTML in this field control in Edit mode.</summary>
	public override object Value
	{
		get
		{
			return Html;
		}
		set
		{
			if (!(value is string))
			{
				Html = string.Empty;
			}
			else
			{
				Html = (string)value;
			}
		}
	}

	/// <summary>Gets or sets the constraint that allows external URLs in the HTML when validating the value in this RichHtmlField object.</summary>
	[Browsable(true)]
	public bool AllowExternalUrls
	{
		get
		{
			return !base.ValidationContext.RestrictUrlsToSiteCollection;
		}
		set
		{
			if (value)
			{
				base.ValidationContext.RestrictUrlsToSiteCollection = false;
				base.ValidationContext.GuidOfThisSiteCollection = Guid.Empty;
			}
			else
			{
				base.ValidationContext.RestrictUrlsToSiteCollection = true;
			}
		}
	}

	/// <summary>Gets or sets the constraint that allows font element tags to be added to the HTML.</summary>
	/// <returns>When this flag is set to false, &lt;font&gt; element tags are not allowed in the HTML.</returns>
	[Browsable(true)]
	public bool AllowFonts
	{
		get
		{
			return base.ValidationContext.AllowFonts;
		}
		set
		{
			base.ValidationContext.AllowFonts = value;
		}
	}

	/// <summary>Gets or sets the flag that enables the reusable content picker button when editing this field.</summary>
	[Browsable(true)]
	public bool AllowReusableContent
	{
		get
		{
			return base.ValidationContext.AllowReusableContent;
		}
		set
		{
			if (value)
			{
				if (forceDisallowReusableContent)
				{
					value = false;
				}
				if (SPContext.Current != null && SPContext.Current.Site != null && SPContext.Current.SiteFeatures[FeatureIds.PublishingResources] == null)
				{
					value = false;
				}
			}
			base.ValidationContext.AllowReusableContent = value;
		}
	}

	/// <summary>Gets or sets the constraint that allows heading tags to be added to the HTML.</summary>
	/// <returns>When this flag is set to false, heading tags are not allowed in the HTML.</returns>
	[Browsable(true)]
	public bool AllowHeadings
	{
		get
		{
			return base.ValidationContext.AllowHeadings;
		}
		set
		{
			base.ValidationContext.AllowHeadings = value;
		}
	}

	/// <summary>Gets or sets the constraint that allows hyperlinks to be added to the HTML.</summary>
	/// <returns>When this flag is set to false, hyperlinks are not allowed in the HTML.</returns>
	[Browsable(true)]
	public bool AllowHyperlinks
	{
		get
		{
			return base.ValidationContext.AllowHyperlinks;
		}
		set
		{
			base.ValidationContext.AllowHyperlinks = value;
		}
	}

	/// <summary>Gets or sets the constraint that allows image tags to be added to the HTML.</summary>
	/// <returns>When this flag is set to false, image tags are not allowed in the HTML.</returns>
	[Browsable(true)]
	public bool AllowImages
	{
		get
		{
			return base.ValidationContext.AllowImages;
		}
		set
		{
			base.ValidationContext.AllowImages = value;
		}
	}

	/// <summary>Gets or sets the constraint that allows list tags to be added to the HTML.</summary>
	/// <returns>When this flag is set to false, list tags are not allowed in the HTML.</returns>
	[Browsable(true)]
	public bool AllowLists
	{
		get
		{
			return base.ValidationContext.AllowLists;
		}
		set
		{
			base.ValidationContext.AllowLists = value;
		}
	}

	/// <summary>Gets or sets the constraint that allows table handling tags to be added to the HTML.</summary>
	/// <returns>When this flag is set to false, table handling tags are not allowed in the HTML.</returns>
	[Browsable(true)]
	public bool AllowTables
	{
		get
		{
			return base.ValidationContext.AllowTables;
		}
		set
		{
			base.ValidationContext.AllowTables = value;
		}
	}

	/// <summary>Gets or sets the constraint that allows explicit text markup tags, such as bold and italic, to be added to the HTML.</summary>
	/// <returns>When this flag is set to false, explicit text markup tags, such as bold and italic, are not allowed in the HTML.</returns>
	[Browsable(true)]
	public bool AllowTextMarkup
	{
		get
		{
			return base.ValidationContext.AllowTextMarkup;
		}
		set
		{
			base.ValidationContext.AllowTextMarkup = value;
		}
	}

	[Browsable(true)]
	public bool AllowEmbedding
	{
		get
		{
			return base.ValidationContext.AllowEmbedding;
		}
		set
		{
			base.ValidationContext.AllowEmbedding = value;
		}
	}

	/// <summary>Gets or sets a value that indicates whether basic formatting buttons are enabled or disabled.</summary>
	/// <returns>Set the property to true if you do not want to make basic formatting buttons available.</returns>
	[Browsable(true)]
	public bool DisableBasicFormattingButtons
	{
		get
		{
			return mylclDisableBasicFormattingButtons;
		}
		set
		{
			mylclDisableBasicFormattingButtons = value;
		}
	}

	[Browsable(true)]
	public bool AllowDragDrop
	{
		get
		{
			return mylclAllowDragDrop;
		}
		set
		{
			mylclAllowDragDrop = value;
		}
	}

	/// <summary>Gets or sets the URL to a location in this site collection that will be added to the top of the Look In section of the Asset Picker dialog box when selecting an image source URL. </summary>
	/// <returns>Defaults to String.Empty.</returns>
	[Browsable(true)]
	public string DefaultAssetImageLocation
	{
		get
		{
			return mylclDefaultAssetImageLocation;
		}
		set
		{
			mylclDefaultAssetImageLocation = value;
		}
	}

	/// <summary>Gets or sets a value that indicates whether custom styles are enabled or disabled.</summary>
	/// <returns>Set this property to true if you do not want custom styles.</returns>
	[Browsable(true)]
	public bool DisableCustomStyles
	{
		get
		{
			return mylclDisableCustomStyles;
		}
		set
		{
			mylclDisableCustomStyles = value;
		}
	}

	/// <summary>Constructs a new default instance of the RichHtmlField control object.</summary>
	public RichHtmlField()
	{
		if (HttpContext.Current != null)
		{
			ConsoleUtilities.FormContextMode = ConsoleUtilities.GetContextualFormModeFromPostedForm();
		}
	}

	private void SetInternalHtml(string value, bool encodeForEdit)
	{
		ChildHtmlEditor.Html = ((encodeForEdit && Field != null) ? Field.GetFieldValueForEdit(value) : value);
	}

	/// <summary>Overridden.</summary>
	/// <param name="e">A System.EventArgs object that contains information about the event.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		if (!base.IsFieldValueCached && Field != null)
		{
			((HtmlField)Field).PreviewValueSize = PreviewValueSize;
		}
	}

	/// <summary>Overridden.</summary>
	/// <param name="e">A System.EventArgs object that contains information about the event.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		EnsureChildControls();
		base.OnLoad(e);
		if (!string.IsNullOrEmpty(EvaluatedStyleSheet))
		{
			CssRegistration.Register(EvaluatedStyleSheet);
		}
	}

	/// <summary>Overridden.</summary>
	/// <param name="e">A System.EventArgs object that contains information about the event.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		if (base.ControlMode == SPControlMode.Display)
		{
			Controls.Clear();
		}
		base.OnPreRender(e);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		if (base.ControlMode == SPControlMode.Edit && mylclHtmlEditor != null)
		{
			mylclHtmlEditor.UpdateHtmlWithWebParts();
		}
		base.Render(output);
	}

	internal string RenderHtmlWithWebPartsForInput(string html)
	{
		StringBuilder stringBuilder = new StringBuilder();
		using (TextWriter textWriter = new StringWriter(stringBuilder, CultureInfo.InvariantCulture))
		{
			HtmlTextWriter htmlTextWriter = CreateHtmlTextWriter(Context, textWriter);
			RenderHtmlForInput(htmlTextWriter, html);
			htmlTextWriter.Close();
		}
		return stringBuilder.ToString();
	}

	private static HtmlTextWriter CreateHtmlTextWriter(HttpContext context, TextWriter textWriter)
	{
		HtmlTextWriter htmlTextWriter = null;
		if (context.Request != null && context.Request.Browser != null)
		{
			htmlTextWriter = context.Request.Browser.CreateHtmlTextWriter(textWriter);
		}
		if (htmlTextWriter == null)
		{
			htmlTextWriter = new Html32TextWriter(textWriter);
		}
		return htmlTextWriter;
	}

	/// <summary>Override to allow render pattern to show a short message and to allow the field control to show the full HTML value.</summary>
	/// <param name="output">An HtmlTextWriter object to receive and render the output.</param>
	protected override void RenderFieldForDisplay(HtmlTextWriter output)
	{
		if (ItemFieldValue is string storageHtml)
		{
			bool canCacheResults = true;
			string value = HtmlEditorInternal.ConvertStorageFormatToViewFormat(storageHtml, out canCacheResults);
			string fieldValueAsHtml = Field.GetFieldValueAsHtml(value);
			RenderHtmlForDisplay(output, fieldValueAsHtml);
			if (!canCacheResults)
			{
				base.CanCacheRenderedFieldValue = false;
			}
		}
	}

	/// <summary>Validates the content posted to this control.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Validate()
	{
		string text = Value as string;
		if (base.IsValid && (ValueHasChanged || (Field != null && Field.Required && string.IsNullOrEmpty(text))) && Field is HtmlField htmlField)
		{
			HtmlValidationContext htmlValidationContext = base.ValidationContext;
			HtmlValidationContext htmlValidationContext2 = new HtmlValidationContext();
			bool allowIframes = (htmlValidationContext.AllowIframes = htmlField.RichText && htmlField.RichTextMode == SPRichTextMode.FullHtml);
			htmlValidationContext2.AllowIframes = allowIframes;
			bool tagsWereDropped = false;
			bool urlsWereDropped = false;
			string value = htmlValidationContext2.ValidateHtml(text, out tagsWereDropped, out urlsWereDropped);
			SetInternalHtml(value, encodeForEdit: false);
			text = RemoveReusableContentHeader(text);
			string text2 = htmlValidationContext.ValidateHtml(text, out tagsWereDropped, out urlsWereDropped);
			text2 = AddReusableContentHeader(text2);
			if (tagsWereDropped || urlsWereDropped)
			{
				base.IsValid = false;
				base.ErrorMessage = htmlValidationContext.AllowedTagsSettingsMessage + Resources.GetString("FieldControlsValidationClickAutoCorrect");
				ValidatedHtml = text2;
			}
			else if (string.IsNullOrEmpty(text2) && htmlField.Required)
			{
				base.IsValid = false;
				base.ErrorMessage = Resources.GetString("FieldControlsValidationRequiredContent");
				ValidatedHtml = string.Empty;
			}
			else
			{
				base.IsValid = true;
				base.ErrorMessage = string.Empty;
			}
			if (!base.IsValid)
			{
				ULS.SendTraceTag(926442343u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "{0} OSafe validation failed by dropping tags[{1}] or urls[{2}] or emptyRequiredValue[{3}]. TagSettings[{4}] URLSettings[{5}].", base.tracingIdentifier, tagsWereDropped.ToString(CultureInfo.InvariantCulture), urlsWereDropped.ToString(CultureInfo.InvariantCulture), (string.IsNullOrEmpty(text2) && htmlField.Required).ToString(CultureInfo.InvariantCulture), htmlValidationContext.AllowedTagsSettingsMessage, HtmlValidationContext.ValidSiteSettingMessage);
			}
		}
	}

	private string RemoveReusableContentHeader(string inputHtml)
	{
		HtmlEditorInternal.GetStorageIdSectionIndexes(inputHtml, out var storageIdSectionIndex, out var storageIdSectionSuffixIndex);
		if (storageIdSectionIndex >= 0 && storageIdSectionSuffixIndex >= 0)
		{
			reusableContentHeader = inputHtml.Substring(0, storageIdSectionSuffixIndex);
			return inputHtml.Substring(storageIdSectionSuffixIndex);
		}
		reusableContentHeader = string.Empty;
		return inputHtml;
	}

	private string AddReusableContentHeader(string validatedHtml)
	{
		return reusableContentHeader + validatedHtml;
	}

	/// <summary>Populates the properties of the child edit control based on properties of this control.</summary>
	/// <param name="editControl">The EditControl object to be populated.</param>
	protected override void PopulateEditControlFields(object editControl)
	{
		HtmlEditor htmlEditor = editControl as HtmlEditor;
		htmlEditor.Field = this;
		mylclHtmlEditor = htmlEditor;
		Controls.Add(mylclHtmlEditor);
		if (Field != null)
		{
			_ = Field.Id;
			if (Field.Id == FieldId.ReusableHtml)
			{
				AllowReusableContent = false;
				forceDisallowReusableContent = true;
			}
		}
		if (AllowReusableContent)
		{
			AllowReusableContent = true;
		}
		if (base.ValidationContext.RestrictUrlsToSiteCollection)
		{
			base.ValidationContext.GuidOfThisSiteCollection = BaseRichField.DefaultValidSiteId(Web.Site);
		}
		SPListItem listItem = ListItem;
		Guid guid = Guid.Empty;
		object obj = listItem.Properties["RcaContentField"];
		if (obj != null)
		{
			try
			{
				guid = new Guid(obj.ToString());
			}
			catch (FormatException)
			{
				ULS.SendTraceTag(913274740u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "the GUID {0} in the page property {1} is invalid - ignoring", obj.ToString(), "RcaContentField");
			}
		}
		if (!(guid != Guid.Empty) || guid.CompareTo(Field.Id) != 0)
		{
			return;
		}
		CrossSiteIdentifier crossSiteIdentifier = new CrossSiteIdentifier();
		if (!crossSiteIdentifier.InitializeFromPropertiesOfItem(listItem, "RcaSourceDocId"))
		{
			return;
		}
		SPSite site = SPContext.GetContext(HttpContext.Current).Site;
		try
		{
			using SPSite sPSite = new SPSite(crossSiteIdentifier.SiteId, site.Zone);
			using SPWeb sPWeb = sPSite.OpenWeb(crossSiteIdentifier.WebId);
			SPFile file = sPWeb.GetFile(crossSiteIdentifier.ItemId);
			RcaUtilities.PagificationState pagificationState = RcaUtilities.GetPagificationState(listItem);
			if (file != null && file.Exists)
			{
				mylclHtmlEditor.RcaSourceDocumentProgId = file.ProgID;
				mylclHtmlEditor.RcaSourceDocumentUrl = CommonUtilities.ConvertToAbsoluteUrl(file.ServerRelativeUrl, sPSite);
				mylclHtmlEditor.RcaSourceDocumentReadable = file.Item.DoesUserHavePermissions(SPBasePermissions.OpenItems);
				mylclHtmlEditor.RcaTargetPageWritable = ListItem.DoesUserHavePermissions(SPBasePermissions.EditListItems);
				mylclHtmlEditor.UseIntranetMode = ListItem.DoesUserHavePermissions(SPBasePermissions.UseClientIntegration);
				mylclHtmlEditor.RcaTargetPageEdited = pagificationState == RcaUtilities.PagificationState.HandEdited;
				mylclHtmlEditor.UpdateFromSourceDocument += PerformUpdateFromSourceDocument;
			}
		}
		catch (FileNotFoundException ex2)
		{
			ULS.SendTraceTag(1090578u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "exception {0} trying to get the source file that page {1} was generated from - may have been deleted", ex2.ToString(), CommonUtilities.CurrentUri.AbsolutePath);
		}
	}

	internal void PerformUpdateFromSourceDocument(object sender, EventArgs e)
	{
		RcaUpdateContext rcaUpdateContext = new RcaUpdateContext();
		rcaUpdateContext.listItemId = ListItem.ID;
		rcaUpdateContext.webUrl = Web.Url;
		rcaUpdateContext.userToken = Web.CurrentUser.UserToken;
		rcaUpdateContext.NavigateWhenDoneUrl = SPHttpUtility.UrlPathDecode(base.PageUri.AbsoluteUri, allowHashParameter: false);
		rcaUpdateContext.RedirectWhenFinished = true;
		rcaUpdateContext.UserCanCancel = false;
		rcaUpdateContext.TotalOperationsToBePerformed = 0;
		rcaUpdateContext.OperationsPerformed = 0;
		rcaUpdateContext.MillisecondsToWaitForFinish = 1000;
		rcaUpdateContext.WaitMessage = Resources.GetString("CreatePageFromDocWaitMessage");
		rcaUpdateContext.Title = Resources.GetString("LroUpdatingRcaPage");
		string url = rcaUpdateContext.Start(SPContext.Current.Web);
		SPUtility.Redirect(url, SPRedirectFlags.Default, HttpContext.Current);
	}

	/// <summary>Overridden to handle additional tracking properties.</summary>
	public override void UpdateFieldValueInItem()
	{
		if (!string.IsNullOrEmpty(mylclHtmlEditor.RcaSourceDocumentUrl))
		{
			string text = ItemFieldValue as string;
			base.UpdateFieldValueInItem();
			if (text != null && !text.Equals(ItemFieldValue as string, StringComparison.Ordinal))
			{
				RcaUtilities.SetPagificationState(ListItem, RcaUtilities.PagificationState.HandEdited);
			}
		}
		else
		{
			base.UpdateFieldValueInItem();
		}
	}
}
