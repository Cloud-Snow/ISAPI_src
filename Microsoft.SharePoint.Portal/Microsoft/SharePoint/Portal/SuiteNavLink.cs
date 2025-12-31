namespace Microsoft.SharePoint.Portal;

internal class SuiteNavLink
{
	public string Id;

	public string Text;

	public string Title;

	public string Url;

	public SuiteNavLink(string Id = null, string Text = null, string Title = null, string Url = null)
	{
		this.Id = Id;
		this.Text = Text;
		this.Title = Title;
		this.Url = Url;
	}
}
