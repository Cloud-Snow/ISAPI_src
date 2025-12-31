using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>This class and its members are reserved for internal use and are not intended to be used directly from your code.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ParseChildren(true)]
[PersistChildren(true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPWebPartsConnectionBuilder : Control
{
	private SPWebPartConnectionCollection m_spConnections;

	/// <summary>For internal use only.</summary>
	[DefaultValue(null)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Content)]
	[EditorBrowsable(EditorBrowsableState.Never)]
	[MergableProperty(false)]
	[PersistenceMode(PersistenceMode.InnerDefaultProperty)]
	public SPWebPartConnectionCollection SPWebPartConnections
	{
		get
		{
			if (m_spConnections == null)
			{
				m_spConnections = new SPWebPartConnectionCollection();
			}
			return m_spConnections;
		}
	}

	public SPWebPartsConnectionBuilder()
	{
	}

	/// <param name="connectionCollection"></param>
	public SPWebPartsConnectionBuilder(SPWebPartConnectionCollection connectionCollection)
	{
		m_spConnections = connectionCollection;
	}
}
