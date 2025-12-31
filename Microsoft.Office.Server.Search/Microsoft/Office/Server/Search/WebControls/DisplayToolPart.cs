using System.Web.UI;
using System.Web.UI.WebControls;

namespace Microsoft.Office.Server.Search.WebControls;

public abstract class DisplayToolPart : ScriptToolPart
{
	protected TextBox _AlternateErrorMessageTextBox;

	internal void LoadWebPartAlternateErrorMessage(DisplayScriptWebPart webpart)
	{
		if (webpart.AlternateErrorMessage != null)
		{
			_AlternateErrorMessageTextBox.Text = webpart.AlternateErrorMessage;
		}
		else
		{
			_AlternateErrorMessageTextBox.Text = "";
		}
	}

	internal void SetWebPartAlternateErrorMessage(DisplayScriptWebPart webpart)
	{
		if (string.IsNullOrEmpty(_AlternateErrorMessageTextBox.Text))
		{
			webpart.AlternateErrorMessage = null;
		}
		else
		{
			webpart.AlternateErrorMessage = _AlternateErrorMessageTextBox.Text;
		}
	}

	internal void CreateToolpaneAlternateErrorSection(ControlCollection collection)
	{
		_AlternateErrorMessageTextBox = new TextBox();
		_AlternateErrorMessageTextBox.ID = ToolPartQualifier + "ErrorMessageTextBox";
		_AlternateErrorMessageTextBox.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.CBS_AlternateErrorMessage_Tooltip);
		collection.Add(ScriptToolPart.AddToolPaneProperty(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.CBS_AlternateErrorMessage), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.CBS_AlternateErrorMessage_Tooltip), _AlternateErrorMessageTextBox));
	}
}
