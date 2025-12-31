using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.WebControls;

internal class ListValue : Microsoft.Office.Server.Search.WebControls.LineValue
{
	public List<Microsoft.Office.Server.Search.WebControls.ListAttribute> Attributes { get; private set; }

	public List<Microsoft.Office.Server.Search.WebControls.LineItem> Items { get; private set; }

	public ListValue()
	{
		Attributes = new List<Microsoft.Office.Server.Search.WebControls.ListAttribute>();
		Items = new List<Microsoft.Office.Server.Search.WebControls.LineItem>();
	}
}
