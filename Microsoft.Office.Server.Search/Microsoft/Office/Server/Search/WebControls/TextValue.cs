using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.WebControls;

internal class TextValue : Microsoft.Office.Server.Search.WebControls.LineValue
{
	public List<Microsoft.Office.Server.Search.WebControls.LineAttribute> Attributes { get; set; }

	public string Text { get; set; }

	public TextValue()
	{
		Attributes = new List<Microsoft.Office.Server.Search.WebControls.LineAttribute>();
	}
}
