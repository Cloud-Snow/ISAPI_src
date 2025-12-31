using System;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using System.Xml.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>Displays area content.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:tocpart")]
public sealed class TOCPart : TableOfContentsWebPart
{
	private bool savePropertySet;

	private bool defaultValuesApplied;

	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public bool DefaultValuesApplied
	{
		get
		{
			return defaultValuesApplied;
		}
		set
		{
			defaultValuesApplied = value;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void AfterDeserialize()
	{
		checked
		{
			try
			{
				ApplyDefaultValues();
				UnknownXmlElementCollection unknownXmlElements = base.UnknownXmlElements;
				for (int num = unknownXmlElements.Count - 1; num >= 0; num--)
				{
					XmlElement xmlElement = unknownXmlElements[num];
					ProcessUnknownProperty(xmlElement);
					unknownXmlElements.Remove(xmlElement);
					SetSavePropertyWhenUnload();
				}
				base.AfterDeserialize();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(926509165u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.Unexpected, "AfterDeserialize failed with the following error: " + ex.ToString());
			}
		}
	}

	private void ProcessUnknownProperty(XmlElement unknownProperty)
	{
		string name = unknownProperty.Name;
		string innerXml = unknownProperty.InnerXml;
		switch (name)
		{
		case "NumberOfTopLevelColumns":
		{
			int result = 0;
			if (int.TryParse(innerXml, out result))
			{
				base.DisplayColumns = result;
			}
			break;
		}
		case "CategoryID":
		{
			Guid anchorGuid = Guid.Empty;
			try
			{
				anchorGuid = new Guid(innerXml);
			}
			catch (ArgumentNullException)
			{
				anchorGuid = Guid.Empty;
			}
			catch (FormatException)
			{
				anchorGuid = Guid.Empty;
			}
			if (anchorGuid == Guid.Empty)
			{
				break;
			}
			Guid siteId = SPContext.Current.Site.ID;
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(siteId);
				if (sPSite != null)
				{
					SPWeb sPWeb = null;
					try
					{
						sPWeb = sPSite.OpenWeb(anchorGuid);
						base.AnchorLocation = sPWeb.ServerRelativeUrl;
						return;
					}
					catch (SPException ex3)
					{
						ULS.SendTraceTag(926509166u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.High, "Can not get ServerRelativeUrl for web with id {0} due to {1}", anchorGuid.ToString(), ex3.ToString());
						return;
					}
					finally
					{
						if (sPWeb != null)
						{
							sPWeb.Close();
							sPWeb = null;
						}
					}
				}
			});
			break;
		}
		}
	}

	private void ApplyDefaultValues()
	{
		if (DefaultValuesApplied)
		{
			return;
		}
		base.DisplayColumns = 2;
		base.ShowPages = false;
		Guid siteId = SPContext.Current.Site.ID;
		Guid webId = SPContext.Current.Web.ID;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(siteId);
			SPWeb sPWeb = null;
			try
			{
				sPWeb = sPSite.OpenWeb(webId);
				if (sPWeb != null)
				{
					base.AnchorLocation = sPWeb.ServerRelativeUrl;
				}
			}
			finally
			{
				sPWeb?.Close();
			}
		});
		DefaultValuesApplied = true;
		SetSavePropertyWhenUnload();
	}

	private void SetSavePropertyWhenUnload()
	{
		if (!savePropertySet)
		{
			try
			{
				base.SaveProperties = true;
			}
			catch (WebPartPageUserException ex)
			{
				base.SaveProperties = false;
				ULS.SendTraceTag(926509167u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.High, "Trying to save webpart properties in AfterDeserialize failed with the following error: " + ex.ToString());
			}
			savePropertySet = true;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		SQM.SetDpBitsOr(SQMDP.DATAID_UPGRADEWEBCONTROLSOM, 1u);
		base.OnInit(e);
	}

	/// <summary>Initializes a new instance of the TOCPart class.</summary>
	public TOCPart()
	{
	}
}
