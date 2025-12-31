using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Xml;
using Microsoft.Office.DocumentManagement;
using Microsoft.Office.RecordsManagement.InformationPolicy;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.PolicyFeatures;

/// <summary>Provides the Policy ID for the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.PolicyAudit" /> objects.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PolicyAudit : IPolicyFeature
{
	internal class Configuration
	{
		public bool afView;

		public bool afUpdate;

		public bool afCheckInOut;

		public bool afMoveCopy;

		public bool afDeleteRestore;

		public Configuration()
		{
			afView = (afUpdate = (afCheckInOut = (afMoveCopy = (afDeleteRestore = false))));
		}
	}

	private const string strXmlRootNode = "Audit";

	private const string strXmlViewNode = "View";

	private const string strXmlUpdateNode = "Update";

	private const string strXmlCheckInOutNode = "CheckInOut";

	private const string strXmlMoveCopyNode = "MoveCopy";

	private const string strXmlDeleteRestoreNode = "DeleteRestore";

	private const string strGuidValue = "Audit Item Guid";

	private const string strHandlerName = "Policy Auditing";

	/// <summary>Gets the unique identifier of the policy.</summary>
	public static string PolicyId => "Microsoft.Office.RecordsManagement.PolicyFeatures.PolicyAudit";

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.PolicyAudit" /> class.</summary>
	public PolicyAudit()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="feature"></param>
	public void OnGlobalCustomDataChange(PolicyFeature feature)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="policyItem"></param>
	/// <param name="ct"></param>
	public void OnCustomDataChange(PolicyItem policyItem, SPContentType ct)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="ct"></param>
	public void Register(SPContentType ct)
	{
		CommonUtility.AddEventHandler(ct, "Policy Auditing", typeof(AuditHandler), SPEventReceiverType.ItemAdded, 1100, SPEventReceiverSynchronization.Synchronous);
		CommonUtility.AddEventHandler(ct, "Policy Auditing", typeof(AuditHandler), SPEventReceiverType.ItemUpdated, 1101, SPEventReceiverSynchronization.Synchronous);
		CommonUtility.AddEventHandler(ct, "Policy Auditing", typeof(AuditHandler), SPEventReceiverType.ItemCheckedIn, 1102, SPEventReceiverSynchronization.Synchronous);
		CommonUtility.AddEventHandler(ct, "Policy Auditing", typeof(AuditHandler), SPEventReceiverType.ItemUncheckedOut, 1103, SPEventReceiverSynchronization.Synchronous);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="ct"></param>
	public void UnRegister(SPContentType ct)
	{
		CommonUtility.RemoveEventHandler(ct, "Policy Auditing", SPEventReceiverType.ItemAdded);
		CommonUtility.RemoveEventHandler(ct, "Policy Auditing", SPEventReceiverType.ItemUpdated);
		CommonUtility.RemoveEventHandler(ct, "Policy Auditing", SPEventReceiverType.ItemCheckedIn);
		CommonUtility.RemoveEventHandler(ct, "Policy Auditing", SPEventReceiverType.ItemUncheckedOut);
	}

	internal static Configuration ConfigurationFromPolicy(string strPolicy)
	{
		Configuration configuration = new Configuration();
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(strPolicy)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		configuration.afUpdate = AuditFlagFromNodeName(xmlDocument, "Update");
		configuration.afView = AuditFlagFromNodeName(xmlDocument, "View");
		configuration.afCheckInOut = AuditFlagFromNodeName(xmlDocument, "CheckInOut");
		configuration.afMoveCopy = AuditFlagFromNodeName(xmlDocument, "MoveCopy");
		configuration.afDeleteRestore = AuditFlagFromNodeName(xmlDocument, "DeleteRestore");
		return configuration;
	}

	internal static string PolicyFromConfiguration(Configuration config)
	{
		XmlDocument xmlDocument = new XmlDocument();
		XmlNode xmlNode = xmlDocument.CreateNode(XmlNodeType.Element, "Audit", "");
		xmlDocument.AppendChild(xmlNode);
		if (config.afUpdate)
		{
			xmlNode.AppendChild(NodeFromAuditFlag(xmlDocument, "Update"));
		}
		if (config.afView)
		{
			xmlNode.AppendChild(NodeFromAuditFlag(xmlDocument, "View"));
		}
		if (config.afCheckInOut)
		{
			xmlNode.AppendChild(NodeFromAuditFlag(xmlDocument, "CheckInOut"));
		}
		if (config.afMoveCopy)
		{
			xmlNode.AppendChild(NodeFromAuditFlag(xmlDocument, "MoveCopy"));
		}
		if (config.afDeleteRestore)
		{
			xmlNode.AppendChild(NodeFromAuditFlag(xmlDocument, "DeleteRestore"));
		}
		return xmlDocument.InnerXml;
	}

	private static SPAuditMaskType AuditMaskFromConfiguration(Configuration config)
	{
		SPAuditMaskType sPAuditMaskType = SPAuditMaskType.None;
		if (config.afUpdate)
		{
			sPAuditMaskType |= SPAuditMaskType.Update;
		}
		if (config.afView)
		{
			sPAuditMaskType |= SPAuditMaskType.View;
		}
		if (config.afCheckInOut)
		{
			sPAuditMaskType |= (SPAuditMaskType)3;
		}
		if (config.afMoveCopy)
		{
			sPAuditMaskType |= (SPAuditMaskType)6144;
		}
		if (config.afDeleteRestore)
		{
			sPAuditMaskType |= (SPAuditMaskType)520;
		}
		return sPAuditMaskType;
	}

	private static XmlNode NodeFromAuditFlag(XmlDocument xmld, string strNode)
	{
		return xmld.CreateNode(XmlNodeType.Element, strNode, "");
	}

	private static bool AuditFlagFromNodeName(XmlDocument xmld, string strNode)
	{
		bool result = false;
		XmlNode xmlNode = xmld.SelectSingleNode("Audit/" + strNode);
		if (xmlNode != null)
		{
			result = true;
		}
		return result;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="site"></param>
	/// <param name="policyItem"></param>
	/// <param name="listItem"></param>
	public bool ProcessListItem(SPSite site, PolicyItem policyItem, SPListItem listItem)
	{
		return SetAuditMaskOnListItem(policyItem, listItem);
	}

	internal static bool SetAuditMaskOnListItem(PolicyItem policyItem, SPListItem listItem)
	{
		if (!string.IsNullOrEmpty(policyItem.CustomData))
		{
			SPAuditMaskType maskPolicy = AuditMaskFromConfiguration(ConfigurationFromPolicy(policyItem.CustomData));
			if (maskPolicy != listItem.Audit.AuditFlags)
			{
				CommonUtilities.RunWithElevatedSiteAndWebEx(listItem.Web.Site, listItem.Web, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: true, delegate(SPSite siteElev, SPWeb webElev, bool isNewUserToken)
				{
					if (isNewUserToken)
					{
						try
						{
							SPList sPList = webElev.Lists[listItem.ParentList.ID];
							listItem = sPList.GetItemById(listItem.ID);
						}
						catch (ArgumentException)
						{
							ULS.SendTraceTag(1955613u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Unable to set audit flags for item because it has not been checked in yet: {0} in list {1}", listItem.ID.ToString(CultureInfo.InvariantCulture), listItem.ParentList.RootFolder.ServerRelativeUrl);
							return;
						}
					}
					listItem.Audit.AuditFlags = maskPolicy;
					listItem.Audit.Update();
				});
			}
		}
		return true;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="site"></param>
	/// <param name="listItem"></param>
	public bool ProcessListItemOnRemove(SPSite site, SPListItem listItem)
	{
		return false;
	}
}
