using System;
using System.IO;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.WebControls;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code. Implements a control that provides delegated validation and renders error messages.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class DelegateValidationControl : WebControl, IValidator
{
	/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	/// <param name="validator"></param>
	public delegate void ValidationCallbackDefinition(DelegateValidationControl validator);

	private ValidationCallbackDefinition validationCallback;

	private string controlToValidate;

	private string encodedErrorMessage = string.Empty;

	private bool isInputForm;

	private string columnSpan = string.Empty;

	private string errorMessage = string.Empty;

	private bool isValid = true;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.Gets or sets the delegate that is used to register the callback method to perform the validation.</summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.WebControls.DelegateValidationControl.ValidationCallbackDefinition" /> object that represents the delegate that is used to register the callback method to perform  the validation.</returns>
	public ValidationCallbackDefinition ValidationCallback
	{
		get
		{
			return validationCallback;
		}
		set
		{
			validationCallback = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code. Gets or sets the ID of the control to validate.
	/// </summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the ID of the control to validate.</returns>
	public string ControlToValidate
	{
		get
		{
			return controlToValidate;
		}
		set
		{
			controlToValidate = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code. Gets or sets the HTML encoded error message displayed by the control and clears the value of the <see cref="P:Microsoft.Office.Server.WebControls.DelegateValidationControl.ErrorMessage" /> property when a new EncodedErrorMessage property is set.</summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the encoded error message.</returns>
	public string EncodedErrorMessage
	{
		get
		{
			return encodedErrorMessage;
		}
		set
		{
			encodedErrorMessage = value;
			errorMessage = string.Empty;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code. Gets or sets the value to indicate whether the error message will be rendered for an input form.</summary>
	/// <returns>true if the error message is rendered for an input form; otherwise, false.</returns>
	public bool IsInputForm
	{
		get
		{
			return isInputForm;
		}
		set
		{
			isInputForm = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code. Gets or sets the column span value, which controls HTML table formatting when the validation error is being displayed on the input form.</summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the column span value for rendering the error message on the input form. </returns>
	public string ColumnSpan
	{
		get
		{
			return columnSpan;
		}
		set
		{
			columnSpan = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.Gets or sets the validation error message displayed by the control. When the property is set, the specified value is appended to the current error message string and the value for the <see cref="P:Microsoft.Office.Server.WebControls.DelegateValidationControl.EncodedErrorMessage" /> property is set to match. Specifying null for the value of the property clears the error message.</summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the error message to append to the end of the current error message, or null to clear the value of the validation error message displayed by the control.</returns>
	public string ErrorMessage
	{
		get
		{
			return errorMessage;
		}
		set
		{
			if (value != null && value.Length > 0 && !errorMessage.Contains(value))
			{
				if (errorMessage == null)
				{
					errorMessage = string.Empty;
				}
				else if (errorMessage.Length > 0)
				{
					errorMessage += "<br>";
				}
				errorMessage += value;
				encodedErrorMessage = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(errorMessage);
			}
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code. Gets or sets a value that indicates whether the control being validated passed the validation process. This property is set by the delegate callback function that performs the validation.</summary>
	/// <returns>true if the control being validated passed the validation; otherwise, false.</returns>
	public bool IsValid
	{
		get
		{
			return isValid;
		}
		set
		{
			isValid = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code. Raises the <see cref="E:System.Web.UI.Control.Init" /> event.</summary>
	/// <param name="e">The <see cref="T:System.EventArgs" /> object that contains the event data.</param>
	protected override void OnInit(EventArgs e)
	{
		Page.Validators.Add(this);
		base.OnInit(e);
	}

	/// <summary>Checks to see whether the DelegateValidationControl instance is enabled, and, if so, calls the delegate callback function specified by the <see cref="P:Microsoft.Office.Server.WebControls.DelegateValidationControl.ValidationCallback" /> property to validate the control.</summary>
	public void Validate()
	{
		if (!Enabled)
		{
			isValid = true;
		}
		else if (ValidationCallback != null)
		{
			ValidationCallback(this);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code. Renders the validation error message to the provided <see cref="T:System.Web.UI.HtmlTextWriter" /> object, which writes the content to be rendered on the client.</summary>
	/// <param name="output">The <see cref="T:System.Web.UI.HtmlTextWriter" /> object that receives the error message.</param>
	protected override void Render(HtmlTextWriter output)
	{
		if (output != null && !IsValid && EncodedErrorMessage != null && EncodedErrorMessage.Length > 0)
		{
			output.Write("\n<!-- error description begins -->\n");
			if (IsInputForm)
			{
				RenderInputFormValidationErrorBeforeMessage(output, ColumnSpan);
			}
			else
			{
				RenderValidationErrorBeforeMessage(output);
			}
			SPHttpUtility.HtmlEncode(ErrorMessage, output);
			if (IsInputForm)
			{
				RenderInputFormValidationErrorAfterMessage(output);
			}
			else
			{
				RenderValidationErrorAfterMessage(output);
			}
			output.Write("\n<!-- error description ends -->\n");
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code. Renders the HTML required to display the validation error message in a table.</summary>
	/// <param name="output">The <see cref="T:System.IO.TextWriter" /> object that receives the HTML.</param>
	public static void RenderValidationErrorBeforeMessage(TextWriter output)
	{
		if (output != null)
		{
			output.Write("<table cellpadding=0 cellspacing=0 border=0 class=ms-errorinl><tr><td valign=top><img alt=\"\"");
			HttpEncodingUtility.HtmlUrlAttributeEncode("src", "/_layouts/images/crit_16.gif", output);
			output.Write(" hspace=2></td><td valign=top class=ms-error>");
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code. Renders the HTML required to display the validation error message in a table.</summary>
	/// <param name="output">The <see cref="T:System.IO.TextWriter" /> object that receives the HTML.</param>
	public static void RenderValidationErrorAfterMessage(TextWriter output)
	{
		output?.Write("</td></tr></table>");
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code. Renders the validation error message in an HTML table.</summary>
	/// <param name="output">The <see cref="T:System.IO.TextWriter" /> object that receives the HTML.</param>
	/// <param name="strErrorMessage">The <see cref="T:System.String" /> object that represents the validation error message to display.</param>
	public static void RenderValidationErrorMessage(TextWriter output, string strErrorMessage)
	{
		if (output != null)
		{
			RenderValidationErrorBeforeMessage(output);
			SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(strErrorMessage, output);
			RenderValidationErrorAfterMessage(output);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code. Renders the HTML required to display the validation error message on an input form.</summary>
	/// <param name="output">The <see cref="T:System.IO.TextWriter" /> object that receives the HTML.</param>
	/// <param name="strColumnSpan">The <see cref="T:System.String" /> value that indicates the value of the column span attribute of the input form table cell that contains the table used to display the validation error message.</param>
	public static void RenderInputFormValidationErrorBeforeMessage(TextWriter output, string strColumnSpan)
	{
		if (output != null)
		{
			output.Write("<tr><td ");
			if (strColumnSpan != null && strColumnSpan.Length > 0)
			{
				HttpEncodingUtility.HtmlAttributeEncode("colspan", strColumnSpan, output);
			}
			output.Write(" class=ms-formspacer></td><td>");
			RenderValidationErrorBeforeMessage(output);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code. Renders the HTML required to display the validation error message on an input form.</summary>
	/// <param name="output">The <see cref="T:System.IO.TextWriter" /> object that receives the HTML.</param>
	public static void RenderInputFormValidationErrorAfterMessage(TextWriter output)
	{
		if (output != null)
		{
			RenderValidationErrorAfterMessage(output);
			output.Write("</td></tr>");
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code. Initializes a new instance of the <see cref="T:Microsoft.Office.Server.WebControls.DelegateValidationControl" /> class.</summary>
	public DelegateValidationControl()
	{
	}
}
