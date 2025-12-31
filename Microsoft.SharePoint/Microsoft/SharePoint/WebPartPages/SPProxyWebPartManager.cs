using System;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Provides a way for developers to declare static connections in a content page when a <see cref="T:Microsoft.SharePoint.WebPartPages.SPWebPartManager" /> control is declared in the master page that is associated with the content page.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPProxyWebPartManager : ProxyWebPartManager
{
	private SPWebPartConnectionCollection m_spWebPartConnections;

	[DefaultValue(null)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Content)]
	[EditorBrowsable(EditorBrowsableState.Never)]
	[MergableProperty(false)]
	[PersistenceMode(PersistenceMode.InnerProperty)]
	public SPWebPartConnectionCollection SPWebPartConnections
	{
		get
		{
			if (m_spWebPartConnections == null)
			{
				m_spWebPartConnections = new SPWebPartConnectionCollection();
			}
			return m_spWebPartConnections;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		Page page = Page;
		if (page != null && !base.DesignMode)
		{
			if (!(WebPartManager.GetCurrentWebPartManager(page) is SPWebPartManager webPartManager))
			{
				throw new InvalidOperationException(WebPartPageResource.GetString("SPProxyWebPartManager_WebPartManagerRequired"));
			}
			SPWebPartConnections.SetWebPartManager(webPartManager);
		}
	}

	/// <summary>Initializes a new instance of the SPProxyWebPartManager class.</summary>
	public SPProxyWebPartManager()
	{
	}
}
