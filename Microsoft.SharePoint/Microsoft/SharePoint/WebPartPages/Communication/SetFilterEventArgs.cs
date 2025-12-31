using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Provides a filter expression for a list to the SetFilterEvent of the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IFilterProvider" /> interface.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartParameters instead")]
public class SetFilterEventArgs : EventArgs
{
	private string filterExpression;

	/// <summary>Gets or sets the filter expression for a list provided by a WebPartThat implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IFilterProvider" /> interface when the SetFilterEvent occurs.</summary>
	/// <returns>The provided filter expression.</returns>
	public string FilterExpression
	{
		get
		{
			return filterExpression;
		}
		set
		{
			filterExpression = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.SetFilterEventArgs" /> class.</summary>
	public SetFilterEventArgs()
	{
	}
}
