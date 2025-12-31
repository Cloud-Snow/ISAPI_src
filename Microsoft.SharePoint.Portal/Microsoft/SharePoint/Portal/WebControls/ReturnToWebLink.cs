using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

public class ReturnToWebLink : ReturnLink
{
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void SetUrl()
	{
		m_url = null;
		SPWeb web = SPContext.Current.Web;
		if (web != null)
		{
			m_url = web.Url;
			if (base.Text == null)
			{
				base.Text = web.Title;
			}
		}
	}
}
