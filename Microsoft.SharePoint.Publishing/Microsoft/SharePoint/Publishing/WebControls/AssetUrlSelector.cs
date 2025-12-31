using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Publishing.Fields;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Renders an HTML input field and button or generates ECMAScript that opens the Asset Picker dialog box used to select a link or image URL from a site collection.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[ValidationProperty("AssetUrl")]
public sealed class AssetUrlSelector : WebControl, INamingContainer, IPostBackEventHandler, ICompositeInputControl
{
	private const string CssLaunchButton = "ms-ButtonHeightWidth";

	private const string CssLaunchImageButton = "ms-assetpicker-imagebutton";

	private const string ControlBeginMarkup = "<NOBR>";

	private const string ControlMiddleMarkup = "&nbsp;";

	private const string ControlEndMarkup = "</NOBR>";

	private string cssTextBox = "ms-input";

	private int maxLength;

	private string defaultOpenLocationUrl;

	private bool autoPostBack;

	private bool useImageAssetPicker;

	private bool defaultToLastUsedLocation = true;

	private bool displayLookInSection = true;

	private bool decodeUrlPath = true;

	private ButtonType buttonType;

	private string msaaName;

	private InputFormTextBox textBox;

	private IButtonControl pickerButtonControl;

	private InputFormCustomValidator customUrlValidator;

	private Unit textBoxWidth;

	private bool assetUrlTextBoxVisible = true;

	private bool assetPickerButtonVisible = true;

	private string assetUrlClientID = string.Empty;

	private string assetTextClientID = string.Empty;

	private string clientCallback = string.Empty;

	private bool assetPickerConfigScriptIsRegistered;

	/// <summary>Gets or sets the style for the Asset Picker button. </summary>
	/// <returns>Either ButtonType.Image or ButtonType.Button.</returns>
	/// <exception cref="T:System.InvalidOperationException">The value set in this property is not ButtonType.Image or ButtonType.Button, or else the property was set after child controls were already created.</exception>
	public ButtonType ButtonType
	{
		get
		{
			return buttonType;
		}
		set
		{
			if (pickerButtonControl != null)
			{
				throw new InvalidOperationException();
			}
			if (value != ButtonType.Button && value != ButtonType.Image)
			{
				throw new InvalidOperationException();
			}
			buttonType = value;
		}
	}

	/// <summary>Gets or sets the cascading style sheets (CSS) class for the Asset URL text box.</summary>
	/// <returns>The CSS class for the Asset URL text box.</returns>
	public string CssTextBox
	{
		get
		{
			return cssTextBox;
		}
		set
		{
			if (!string.IsNullOrEmpty(value))
			{
				cssTextBox = value;
			}
		}
	}

	/// <summary>Gets or sets the maximum character length for the asset URL text box. </summary>
	/// <returns>Defaults to a value of <paramref name="0" />, which indicates unlimited character length.The maximum character length for the Asset URL text box or <paramref name="0" /> to indicate no limit.</returns>
	public int MaxLength
	{
		get
		{
			return maxLength;
		}
		set
		{
			maxLength = value;
		}
	}

	/// <summary>Gets and sets the URL for the image when ButtonType is set to ButtonType.Image. Uses a default image when none is specified.</summary>
	/// <returns>The URL for the image when ButtonType is set to ButtonType.Image.</returns>
	public string PickerButtonImage
	{
		get
		{
			if (ViewState["PickerButtonImage"] is string result)
			{
				return result;
			}
			return string.Empty;
		}
		set
		{
			ViewState["PickerButtonImage"] = value;
		}
	}

	/// <summary>Gets or sets the text for the button used to open the Asset Picker dialog box. </summary>
	/// <returns>The text for the button used to open the Asset Pickerdialog box. Uses default text if none is specified.</returns>
	public string PickerButtonText
	{
		get
		{
			if (ViewState["PickerButtonText"] is string result)
			{
				return result;
			}
			return string.Empty;
		}
		set
		{
			ViewState["PickerButtonText"] = value;
		}
	}

	public Unit PickerTextBoxWidth
	{
		get
		{
			return textBoxWidth;
		}
		set
		{
			textBoxWidth = value;
		}
	}

	/// <summary>Gets or sets the string that appears as the Microsoft Active Accessibility (MSAA) name used by Web user interface (UI) accessibility tools.</summary>
	/// <returns>The string that appears as the MSAA name used by Web user interface (UI) accessibility tools.Default is an empty string.</returns>
	public string AccessibilityName
	{
		get
		{
			return msaaName;
		}
		set
		{
			msaaName = value;
		}
	}

	/// <summary>Determines if the Asset Picker dialog box is opened for the purpose of selecting an image URL.</summary>
	/// <returns>true if the Asset Pickerdialog box is opened for the purpose of selecting an image URL; otherwise false (the default).</returns>
	public bool UseImageAssetPicker
	{
		get
		{
			return useImageAssetPicker;
		}
		set
		{
			useImageAssetPicker = value;
		}
	}

	/// <summary>Determines whether the Look In section is hidden when the Asset Picker dialog box is opened. </summary>
	/// <returns>true to show the Look In section when the Asset Picker dialog box is opened; otherwise, false.</returns>
	public bool DisplayLookInSection
	{
		get
		{
			return displayLookInSection;
		}
		set
		{
			displayLookInSection = value;
		}
	}

	/// <summary>Determines whether the last stored location is used to determine the initial location when the Asset Picker dialog box opens.</summary>
	/// <returns>Defaults to true.If set to true, the last stored location is ignored when determining the dialog box's initial location when the Asset Picker dialog box opens. If set to false, when there is no current <see cref="P:Microsoft.SharePoint.Publishing.WebControls.AssetUrlSelector.AssetUrl" /> property value, the Asset Picker  dialog box opens at the location of any <see cref="P:Microsoft.SharePoint.Publishing.WebControls.AssetUrlSelector.DefaultOpenLocationUrl" /> property that is specified or at the known locations for the current site and site collection that are displayed in the Look In section on the left side of the Asset Picker dialog box.</returns>
	public bool DefaultToLastUsedLocation
	{
		get
		{
			return defaultToLastUsedLocation;
		}
		set
		{
			defaultToLastUsedLocation = value;
		}
	}

	/// <summary>Determines if the path of the URL value, up to any number sign (#) or question mark (?) character, is URL-decoded before the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.AssetUrlSelector.AssetUrl" /> property returns it.</summary>
	/// <returns>If set to true, the path of the URL value, up to any number sign (#) or question mark (?) character, is URL-decoded before the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.AssetUrlSelector.AssetUrl" /> property returns it. Otherwise, the path is not URL-decoded.The default is true.</returns>
	public bool DecodeUrlPath
	{
		get
		{
			return decodeUrlPath;
		}
		set
		{
			decodeUrlPath = value;
		}
	}

	/// <summary>Determines whether the text box for the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.AssetUrlSelector.AssetUrl" /> property is rendered. </summary>
	/// <returns>True if the control has rendered correctly; otherwise, False. </returns>
	public bool AssetUrlTextBoxVisible
	{
		get
		{
			return assetUrlTextBoxVisible;
		}
		set
		{
			assetUrlTextBoxVisible = value;
		}
	}

	/// <summary>Determines whether the button control used to open the Asset Picker dialog box is rendered.</summary>
	/// <returns>true to render the button control used to open the Asset Picker dialog box; otherwise false.</returns>
	public bool AssetPickerButtonVisible
	{
		get
		{
			return assetPickerButtonVisible;
		}
		set
		{
			assetPickerButtonVisible = value;
		}
	}

	/// <summary>Gets or sets the client identifier (ID) used to find the HTML element for the URL value returned from the Asset Picker dialog box. </summary>
	/// <returns>Defaults to the client ID of the Asset URL text box control.</returns>
	public string AssetUrlClientID
	{
		get
		{
			return assetUrlClientID;
		}
		set
		{
			assetUrlClientID = value;
		}
	}

	/// <summary>Gets or sets the client identifier (ID) used to find the HTML element for the URL value returned from the Asset Picker dialog box. </summary>
	/// <returns>An empty string (the default).</returns>
	public string AssetTextClientID
	{
		get
		{
			return assetTextClientID;
		}
		set
		{
			assetTextClientID = value;
		}
	}

	/// <summary>Determines if the AssetUrl value is validated to ensure that it is not empty. </summary>
	/// <returns>true to validate the AssetUrl value to ensure that it is not empty; otherwise, false (the default).</returns>
	public bool IsUrlRequired
	{
		get
		{
			if (ViewState["IsUrlRequired"] == null)
			{
				return false;
			}
			return (bool)ViewState["IsUrlRequired"];
		}
		set
		{
			ViewState["IsUrlRequired"] = value;
		}
	}

	/// <summary>Determines if the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.AssetUrlSelector.AssetUrl" /> property value is validated to ensure that it is safe and valid.</summary>
	/// <returns>True if the AssetUrl property value is validated to ensure that is is valid; otherwise; False.</returns>
	public bool ValidateUrl
	{
		get
		{
			if (ViewState["ValidateUrl"] == null)
			{
				return false;
			}
			return (bool)ViewState["ValidateUrl"];
		}
		set
		{
			ViewState["ValidateUrl"] = value;
		}
	}

	/// <summary>Gets or sets the URL to the image that appears at the top of the Asset Picker dialog box. </summary>
	/// <returns>Defaults to an empty string.The URL to the image that appears at the top of the Asset Picker dialog box. </returns>
	public string OverrideDialogImageUrl
	{
		get
		{
			if (ViewState["OverrideDialogImageUrl"] == null)
			{
				return string.Empty;
			}
			return (string)ViewState["OverrideDialogImageUrl"];
		}
		set
		{
			ViewState["OverrideDialogImageUrl"] = value;
		}
	}

	/// <summary>Gets or sets the window features string used when the Asset Picker dialog box opens. </summary>
	/// <returns>Defaults to an empty string.The URL to the window features string used when opening the Asset Picker dialog box. </returns>
	public string OverrideDialogFeatures
	{
		get
		{
			if (ViewState["OverrideDialogFeatures"] == null)
			{
				return string.Empty;
			}
			return (string)ViewState["OverrideDialogFeatures"];
		}
		set
		{
			ViewState["OverrideDialogFeatures"] = value;
		}
	}

	/// <summary>Gets or sets the title text of the Asset Picker dialog box. </summary>
	/// <returns>Defaults to an empty string.The title text of the Asset Picker dialog box. </returns>
	public string OverrideDialogTitle
	{
		get
		{
			if (ViewState["OverrideDialogTitle"] == null)
			{
				return string.Empty;
			}
			return (string)ViewState["OverrideDialogTitle"];
		}
		set
		{
			ViewState["OverrideDialogTitle"] = value;
		}
	}

	/// <summary>Gets or sets instructional description text displayed in the upper area of the Asset Picker dialog box. </summary>
	/// <returns>Defaults to an empty string.</returns>
	public string OverrideDialogDescription
	{
		get
		{
			if (ViewState["OverrideDialogDescription"] == null)
			{
				return string.Empty;
			}
			return (string)ViewState["OverrideDialogDescription"];
		}
		set
		{
			ViewState["OverrideDialogDescription"] = value;
		}
	}

	/// <summary>A flag that determines whether the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.AssetUrl" /> value is validated to ensure that it is in the current site collection.</summary>
	/// <returns>true if the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.AssetUrl" /> value is validated to ensure that it is in the current site collection; the default value is false.</returns>
	public bool AllowExternalUrls
	{
		get
		{
			if (ViewState["AllowExternalUrls"] == null)
			{
				return true;
			}
			return (bool)ViewState["AllowExternalUrls"];
		}
		set
		{
			ViewState["AllowExternalUrls"] = value;
		}
	}

	/// <summary>Gets or sets the URL that the user has typed or selected and enters it in the Asset URL text box. </summary>
	/// <returns>An empty string (the default).</returns>
	public string AssetUrl
	{
		get
		{
			EnsureChildControls();
			if (DecodeUrlPath)
			{
				return SPHttpUtility.UrlPathDecode(UserInputUrl, allowHashParameter: true);
			}
			return UserInputUrl;
		}
		set
		{
			EnsureChildControls();
			UserInputUrl = value;
		}
	}

	private string UserInputUrl
	{
		get
		{
			EnsureChildControls();
			if (textBox != null)
			{
				return textBox.Text;
			}
			return string.Empty;
		}
		set
		{
			EnsureChildControls();
			if (textBox != null)
			{
				textBox.Text = value;
			}
		}
	}

	/// <summary>Gets or sets a client ECMAScript string that specifies a function to call when the Asset Picker dialog box returns a value. </summary>
	/// <returns>A string; the default is an empty string.</returns>
	public string ClientCallback
	{
		get
		{
			return clientCallback;
		}
		set
		{
			clientCallback = value;
		}
	}

	/// <summary>Gets or sets the URL to a location in this site collection to add to the top of the Look In section of the Asset Picker dialog box. </summary>
	/// <returns>Defaults to an empty string.</returns>
	public string DefaultOpenLocationUrl
	{
		get
		{
			if (string.IsNullOrEmpty(defaultOpenLocationUrl) && HttpContext.Current != null)
			{
				if (UseImageAssetPicker)
				{
					return HttpContext.Current.Request.QueryString["DefaultAssetImageLocation"];
				}
				return HttpContext.Current.Request.QueryString["DefaultAssetLocation"];
			}
			return defaultOpenLocationUrl;
		}
		set
		{
			defaultOpenLocationUrl = value;
		}
	}

	/// <summary>Determines whether the page automatically posts information back to the server whenever the Asset Picker dialog box returns a value or when the user presses the ENTER or TAB key in the Asset URL text box.</summary>
	/// <returns>true if the page automatically posts back to the server whenever the Asset Picker dialog box returns a value or the user presses the ENTER or TAB key while the Asset URL text box has the focus.</returns>
	public bool AutoPostBack
	{
		get
		{
			return autoPostBack;
		}
		set
		{
			autoPostBack = value;
		}
	}

	private WebControl PickerButton => (WebControl)pickerButtonControl;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public Control PrimaryInputControl
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			EnsureChildControls();
			if (textBox != null)
			{
				return textBox;
			}
			return null;
		}
	}

	/// <summary>Event that occurs when the Asset Picker dialog box returns a value and AutoPostBack is set to true.</summary>
	public event EventHandler AssetUrlChanged;

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		addUIControlChildren();
		addValidatorChildren();
	}

	private void addUIControlChildren()
	{
		createTextBox();
		createPickerButton();
		if (AssetUrlTextBoxVisible || AssetPickerButtonVisible)
		{
			Controls.Add(new LiteralControl("<NOBR>"));
		}
		Controls.Add(textBox);
		if (AssetUrlTextBoxVisible && string.IsNullOrEmpty(AssetUrlClientID))
		{
			AssetUrlClientID = textBox.ClientID;
		}
		if (AssetUrlTextBoxVisible && AssetPickerButtonVisible)
		{
			Controls.Add(new LiteralControl("&nbsp;"));
		}
		Controls.Add((Control)pickerButtonControl);
		if (AssetUrlTextBoxVisible || AssetPickerButtonVisible)
		{
			Controls.Add(new LiteralControl("</NOBR>"));
		}
	}

	private void createTextBox()
	{
		textBox = new InputFormTextBox();
		textBox.ID = "AssetUrlInput";
		textBox.TextChanged += delegate
		{
			OnAssetUrlChanged(new EventArgs());
		};
		textBox.Attributes["dir"] = "ltr";
		textBox.Attributes["Size"] = "35";
		textBox.Attributes["excludeFromSpellCheck"] = "true";
		textBox.CssClass = CssTextBox;
		if (maxLength > 0)
		{
			textBox.MaxLength = maxLength;
		}
		textBox.Visible = AssetUrlTextBoxVisible;
	}

	private void createPickerButton()
	{
		if (ButtonType == ButtonType.Button)
		{
			Button button = new Button();
			button.UseSubmitBehavior = false;
			button.CssClass = "ms-ButtonHeightWidth";
			button.ID = "PickerLaunchButton";
			button.UseSubmitBehavior = false;
			button.Visible = AssetPickerButtonVisible;
			pickerButtonControl = button;
		}
		else
		{
			if (ButtonType != ButtonType.Image)
			{
				throw new InvalidOperationException();
			}
			ImageButton imageButton = new ImageButton();
			imageButton.ImageUrl = "/_layouts/images/ListPicker.gif";
			imageButton.CssClass = "ms-assetpicker-imagebutton";
			imageButton.ID = "PickerLaunchButton";
			imageButton.Visible = AssetPickerButtonVisible;
			imageButton.ToolTip = Resources.GetString("AssetUrlSelectorBrowseButtonText");
			pickerButtonControl = imageButton;
		}
		pickerButtonControl.Text = Resources.GetString("AssetUrlSelectorBrowseButtonText");
	}

	private void addValidatorChildren()
	{
		if (ValidateUrl)
		{
			customUrlValidator = new InputFormCustomValidator();
			customUrlValidator.ID = "UrlValidator";
			customUrlValidator.EnableClientScript = false;
			customUrlValidator.Display = ValidatorDisplay.Dynamic;
			customUrlValidator.CssClass = "ms-formvalidation";
			customUrlValidator.ControlToValidate = textBox.ID;
			customUrlValidator.ServerValidate += UrlValidationEventHandler;
			customUrlValidator.ErrorMessage = SPHttpUtility.NoEncode(Resources.GetString("AssetPickerDialogInvalidUrlErrorMessageText"));
			Controls.Add(customUrlValidator);
			if (IsUrlRequired)
			{
				RequiredFieldValidator requiredFieldValidator = new RequiredFieldValidator();
				requiredFieldValidator.ID = "UrlRequiredValidator";
				requiredFieldValidator.EnableClientScript = false;
				requiredFieldValidator.Display = ValidatorDisplay.Dynamic;
				requiredFieldValidator.CssClass = "ms-formvalidation";
				requiredFieldValidator.ControlToValidate = textBox.ID;
				requiredFieldValidator.ErrorMessage = "<br/>" + SPHttpUtility.NoEncode(Resources.GetString("AssetPickerDialogUrlRequiredErrorMessageText"));
				Controls.Add(requiredFieldValidator);
			}
		}
	}

	private void UrlValidationEventHandler(object sender, ServerValidateEventArgs eventArgs)
	{
		string value = eventArgs.Value;
		if (string.IsNullOrEmpty(value))
		{
			return;
		}
		if (!CommonUtilities.IsLinkUrlValid(value))
		{
			eventArgs.IsValid = false;
			customUrlValidator.ErrorMessage = SPHttpUtility.NoEncode(Resources.GetString("AssetPickerDialogInvalidUrlErrorMessageText"));
			return;
		}
		HtmlValidationContext htmlValidationContext = new HtmlValidationContext();
		htmlValidationContext.SetDefaultLinkValueConstraints();
		if (!AllowExternalUrls)
		{
			htmlValidationContext.RestrictUrlsToSiteCollection = true;
			htmlValidationContext.GuidOfThisSiteCollection = BaseRichField.DefaultValidSiteId(SPControl.GetContextSite(Context));
		}
		LinkFieldValue linkFieldValue = new LinkFieldValue();
		linkFieldValue.NavigateUrl = value;
		bool tagsWereDropped = false;
		bool urlsWereDropped = false;
		htmlValidationContext.ValidateLinkValue(linkFieldValue, out tagsWereDropped, out urlsWereDropped);
		if (urlsWereDropped)
		{
			eventArgs.IsValid = false;
			if (!AllowExternalUrls)
			{
				customUrlValidator.ErrorMessage = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(Resources.GetString("AssetUrlSelectorExternalUrlsValidationError"));
			}
			else
			{
				customUrlValidator.ErrorMessage = SPHttpUtility.NoEncode(Resources.GetString("AssetPickerDialogInvalidUrlErrorMessageText"));
			}
		}
	}

	private void OnAssetUrlChanged(EventArgs e)
	{
		if (this.AssetUrlChanged != null)
		{
			this.AssetUrlChanged(this, e);
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		CssRegistration.Register("Themable/portal.css");
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		EnsureChildControls();
		if (textBox != null)
		{
			textBox.AutoPostBack = autoPostBack;
			textBox.Width = ((PickerTextBoxWidth.Value != 0.0) ? PickerTextBoxWidth : Width);
			textBox.Text = ((AssetUrl == null) ? string.Empty : AssetUrl);
			string text = ((!string.IsNullOrEmpty(ToolTip)) ? ToolTip : (string.IsNullOrEmpty(AccessibilityName) ? Resources.GetString("AssetPickerDialogAssetTitle") : null));
			if (!string.IsNullOrEmpty(text))
			{
				textBox.ToolTip = text;
			}
		}
		if (PickerButton != null)
		{
			PickerButton.Attributes["onclick"] = GetClientLaunchPickerReference() + "; return false; ";
		}
		if (pickerButtonControl is ImageButton imageButton && !string.IsNullOrEmpty(PickerButtonImage))
		{
			imageButton.ImageUrl = PickerButtonImage;
		}
		if (pickerButtonControl != null && !string.IsNullOrEmpty(PickerButtonText))
		{
			pickerButtonControl.Text = SPHttpUtility.HtmlEncode(PickerButtonText);
		}
		base.OnPreRender(e);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void RenderContents(HtmlTextWriter writer)
	{
		if (!string.IsNullOrEmpty(AccessibilityName))
		{
			string format = "<label style=\"DISPLAY: none;\" for=\"{0}\">{1}</label>";
			string valueToEncode = string.Format(CultureInfo.InvariantCulture, format, new object[2]
			{
				PrimaryInputControl.ClientID,
				SPHttpUtility.HtmlEncode(AccessibilityName)
			});
			writer.Write(SPHttpUtility.NoEncode(valueToEncode));
		}
		base.RenderContents(writer);
	}

	/// <summary>Generates a client ECMAScript string that opens the Asset Picker dialog box with the configuration specified by the properties of this control.</summary>
	/// <returns>A client ECMAScript string that opens the Asset Picker dialog box with the configuration specified by the properties of this control.</returns>
	/// <exception cref="T:System.NullReferenceException">A null reference exception is thrown if the Page and ID properties of this control are not set to a valid System.Web.UI.Page object for registering the required ECMAScript. Either add the control into a control collection on the page or directly set the Page and ID properties.</exception>
	public string GetClientLaunchPickerReference()
	{
		string currentAssetUrl = ((string.IsNullOrEmpty(DefaultOpenLocationUrl) || !string.IsNullOrEmpty(AssetUrl) || DefaultToLastUsedLocation) ? null : string.Format(CultureInfo.InvariantCulture, "'{0}'", new object[1] { SPHttpUtility.EcmaScriptStringLiteralEncode((string)SPUrlExpressionBuilder.EvaluateUrlExpression(DefaultOpenLocationUrl)) }));
		return GetClientLaunchPickerReference(currentAssetUrl);
	}

	/// <summary>Generates a client ECMAScript string used to open the Asset Picker dialog box with the configuration specified by the properties of this control.</summary>
	/// <returns>A client ECMAScript string used to open the Asset Picker dialog box with the configuration specified by the properties of this control.</returns>
	/// <param name="currentAssetUrl">Client ECMAScript string that evaluates a string value to be passed to the Asset Picker dialog box as the current value.</param>
	/// <exception cref="T:System.NullReferenceException">A null reference exception is thrown if the Page property of this control is not set to a valid System.Web.UI.Page object to register the required ECMAScript. Either add the control to a control collection on the page or directly set the Page property.</exception>
	public string GetClientLaunchPickerReference(string currentAssetUrl)
	{
		RegisterAssetPickerConfigScript();
		if (string.IsNullOrEmpty(currentAssetUrl))
		{
			return "APD_LaunchAssetPickerUseConfigCurrentUrl( '" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "' )";
		}
		return "APD_LaunchAssetPicker( " + SPHttpUtility.NoEncode(currentAssetUrl) + ", '" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "' )";
	}

	private void EnsureUniqueClientID()
	{
		if (!assetPickerConfigScriptIsRegistered && SPPageContentManager.IsClientScriptBlockRegistered(Page, typeof(AssetUrlSelector), ClientID))
		{
			ID = Guid.NewGuid().ToString("N", CultureInfo.InvariantCulture);
		}
	}

	private void RegisterAssetPickerConfigScript()
	{
		if (!assetPickerConfigScriptIsRegistered)
		{
			EnsureUniqueClientID();
			SiteAdminUrls.RegisterClientScriptInclude("AssetPickers.js", Page);
			StringBuilder stringBuilder = new StringBuilder(255);
			stringBuilder.Append("with(new AssetPickerConfig(\"");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID));
			stringBuilder.Append("\"))\r\n{\r\n    ");
			stringBuilder.Append(UseImageAssetPicker ? "DefaultAssetImageLocation" : "DefaultAssetLocation");
			stringBuilder.Append("='");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(DefaultOpenLocationUrl));
			stringBuilder.Append("';\r\n    CurrentWebBaseUrl='");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(SiteAdminUrls.GetServerRelativeWebUrl(encodeUrlPath: true)));
			stringBuilder.Append("';\n");
			stringBuilder.Append(" OverrideDialogFeatures=");
			if (SPUtility.ContextCompatibilityLevel < 15)
			{
				stringBuilder.Append(SPHttpUtility.AddQuote(SPHttpUtility.EcmaScriptStringLiteralEncode(OverrideDialogFeatures)));
			}
			else
			{
				string valueToEncode = (string.IsNullOrEmpty(OverrideDialogFeatures) ? "null" : OverrideDialogFeatures);
				stringBuilder.Append(SPHttpUtility.NoEncode(valueToEncode));
			}
			stringBuilder.Append(";\n OverrideDialogTitle='");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(OverrideDialogTitle));
			stringBuilder.Append("';\n OverrideDialogDesc='");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(OverrideDialogDescription));
			stringBuilder.Append("';\n OverrideDialogImageUrl='");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(OverrideDialogImageUrl));
			stringBuilder.Append("';\n AssetUrlClientID='");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(AssetUrlClientID));
			stringBuilder.Append("';\n AssetTextClientID='");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(AssetTextClientID));
			stringBuilder.Append("';\n\n UseImageAssetPicker=");
			stringBuilder.Append(UseImageAssetPicker ? "true" : "false");
			stringBuilder.Append(";\n DefaultToLastUsedLocation=");
			stringBuilder.Append(DefaultToLastUsedLocation ? "true" : "false");
			stringBuilder.Append(";\n DisplayLookInSection=");
			stringBuilder.Append(DisplayLookInSection ? "true" : "false");
			stringBuilder.Append(";\n\n ReturnCallback = ");
			if (!string.IsNullOrEmpty(ClientCallback))
			{
				stringBuilder.Append(SPHttpUtility.NoEncode(ClientCallback));
			}
			else
			{
				stringBuilder.Append("null");
			}
			stringBuilder.Append(";");
			if (AutoPostBack)
			{
				stringBuilder.Append("\r\n\r\n    var oldUrl = GetCurrentAssetUrlValue();\r\n    var userReturnCallbackClientScript = ReturnCallback;\r\n\r\n    ReturnCallback = function(newAssetUrl, newAssetText, configObject, retVal)\r\n    {\r\n        if (!AP_IsEmpty(retVal))\r\n        {\r\n            if(typeof(userReturnCallbackClientScript) == 'function')\r\n            {\r\n                userReturnCallbackClientScript(newAssetUrl, newAssetText, configObject, retVal);\r\n            }\r\n        \r\n            if (retVal.AssetUrl != oldUrl)\r\n            {\r\n                ");
				PostBackOptions options = new PostBackOptions(this, "AssetUrlChanged", null, autoPostBack: true, requiresJavaScriptProtocol: false, trackFocus: true, clientSubmit: true, performValidation: true, null);
				stringBuilder.Append(Page.ClientScript.GetPostBackEventReference(options));
				stringBuilder.Append(";\r\n            }\r\n        }\r\n    }\r\n");
			}
			stringBuilder.Append("}");
			SPPageContentManager.RegisterClientScriptBlock(Page, typeof(AssetUrlSelector), ClientID, stringBuilder.ToString());
			assetPickerConfigScriptIsRegistered = true;
		}
	}

	/// <summary>Called by ASP.NET when the AssetUrlSelector control raises a postback event on the client.
	/// </summary>
	/// <param name="eventArgument">A string containing the name of the event.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	void IPostBackEventHandler.RaisePostBackEvent(string eventArgument)
	{
		OnAssetUrlChanged(new EventArgs());
	}

	/// <summary>Constructs a new <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AssetUrlSelector" /> object.</summary>
	public AssetUrlSelector()
	{
	}
}
