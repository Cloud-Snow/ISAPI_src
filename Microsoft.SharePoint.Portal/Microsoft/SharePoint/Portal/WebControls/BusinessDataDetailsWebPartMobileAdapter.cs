using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.MobileControls;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class BusinessDataDetailsWebPartMobileAdapter : WebPartMobileAdapter
{
	private IView m_view;

	private IEntityInstance m_entityInstance;

	protected new BusinessDataDetailsWebPart Control
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return base.Control as BusinessDataDetailsWebPart;
		}
	}

	private IView GetBdcView
	{
		get
		{
			if (m_view == null)
			{
				m_view = Control.GetBdcView();
			}
			return m_view;
		}
	}

	private IEntityInstance EntityInstance
	{
		get
		{
			if (m_entityInstance == null)
			{
				IEntityInstanceProvider entityInstanceProvider = Control.GetEntityInstanceProvider();
				if (entityInstanceProvider != null)
				{
					m_entityInstance = entityInstanceProvider.GetEntityInstance(GetBdcView);
				}
			}
			return m_entityInstance;
		}
	}

	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	protected override void CreateControlsForSummaryView()
	{
		CreateControlsForWebPartHeader();
		CreateControlsForBusinessDataDetails();
	}

	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	protected override void CreateControlsForDetailView()
	{
	}

	protected string ConstructErrorMessage(Exception ex, bool execution)
	{
		return BdcUtility.ConstructErrorMessage(ex, Control.LobSystemInstance, Control.BdcEntity, execution, displayCredentialsLink: false);
	}

	private void CreateControlsForWebPartHeader()
	{
		Image image = CreateWebPartIcon(WebPartIconLink.NoLink);
		image.BreakAfter = false;
		base.Controls.Add(image);
		base.Controls.Add(CreateWebPartLabel());
	}

	private void CreateControlsForBusinessDataDetails()
	{
		try
		{
			List<string> fields = Control.Fields;
			if (fields == null)
			{
				return;
			}
			IView getBdcView = GetBdcView;
			if (getBdcView == null)
			{
				return;
			}
			IFieldCollection fields2 = getBdcView.Fields;
			Hashtable hashtable = new Hashtable();
			foreach (IField item in fields2)
			{
				hashtable[item.Name] = item;
			}
			IEntityInstance entityInstance = EntityInstance;
			if (entityInstance == null)
			{
				return;
			}
			foreach (string item2 in fields)
			{
				CreateControlsForFieldValue((IField)hashtable[item2], entityInstance[item2]);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1698183009u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex.ToString());
			throw new SPException(ConstructErrorMessage(ex, execution: true));
		}
	}

	private void CreateControlsForFieldValue(IField field, object fieldValue)
	{
		if (field == null)
		{
			return;
		}
		Label label = new Label();
		label.Text = BdcUtility.GetLocalizedName(field);
		label.StyleReference = "MobileFieldLabelStyle";
		label.BreakAfter = false;
		base.Controls.Add(label);
		base.Controls.Add(new SPMobileRightToLeftMark());
		Label label2 = new Label();
		label2.Text = StringResourceManager.GetString(LocStringId.MultPages_ColonSeparator_Label);
		label2.StyleReference = "MobileFieldLabelStyle";
		label2.BreakAfter = false;
		base.Controls.Add(label2);
		base.Controls.Add(new SPMobileNoBreakSpace());
		Label label3 = new Label();
		string text = string.Empty;
		if ("System.DateTime" == field.TypeDescriptor.InterpretedTypeName && fieldValue is DateTime dateTime)
		{
			if (dateTime != DateTime.MinValue)
			{
				SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
				text = SPUtility.FormatDate(contextWeb, contextWeb.RegionalSettings.TimeZone.LocalTimeToUTC(dateTime), SPDateFormat.DateTime);
			}
		}
		else if (fieldValue != null)
		{
			text = fieldValue.ToString();
		}
		label3.Text = text;
		base.Controls.Add(label3);
	}

	public BusinessDataDetailsWebPartMobileAdapter()
	{
	}
}
