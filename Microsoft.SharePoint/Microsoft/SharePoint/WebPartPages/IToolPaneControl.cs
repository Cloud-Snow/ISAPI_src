namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Represents an advanced <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartToolPart" /> Web control.</summary>
public interface IToolPaneControl
{
	/// <summary>Gets the value of the <see cref="P:Microsoft.SharePoint.WebPartPages.WebPart.AuthorizationFilter" /> property from the corresponding Web part when the <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartToolPart" /> is loaded, or sets the value when the <see cref="M:Microsoft.SharePoint.WebPartPages.ToolPart.ApplyChanges" /> method is called.</summary>
	/// <returns>Returns the value of the <see cref="P:Microsoft.SharePoint.WebPartPages.WebPart.AuthorizationFilter" /> property from the corresponding Web Part.</returns>
	string Text { get; set; }
}
