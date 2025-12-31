using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class LikesField : SPFieldNumber, IDisposable
{
	private BaseFieldControl m_FieldControl;

	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			if (m_FieldControl == null)
			{
				m_FieldControl = new NumberField();
			}
			return m_FieldControl;
		}
	}

	public LikesField(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	public LikesField(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Dispose()
	{
		if (m_FieldControl != null)
		{
			m_FieldControl.Dispose();
			m_FieldControl = null;
		}
	}
}
