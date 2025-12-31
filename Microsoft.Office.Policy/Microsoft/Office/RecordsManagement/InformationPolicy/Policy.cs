using System;
using System.Collections;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Xml;
using System.Xml.Schema;
using Microsoft.Office.CompliancePolicy.SharePoint;
using Microsoft.Office.DocumentManagement;
using Microsoft.Office.RecordsManagement.Holds;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.RecordsManagement.PolicyFeatures;
using Microsoft.Office.RecordsManagement.Preservation;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.Utilities.Security;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.RecordsManagement.InformationPolicy;

/// <summary>An information policy residing on a site, or applied to a content type or list.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class Policy : IDisposable
{
	private const string s_strPolicyEventReceiverName = "ProtectInternalFields";

	private const string strPolicyEventData = "<data ContentTypeId='{0}' ContentTypeName='{1}'>{2}</data>";

	internal const string strPolicyTemplateEventData = "<data>{0}</data>";

	internal const string s_strWebHasPolicy = "dlc_webHasPolicy";

	internal const string s_strSiteHasPolicy = "dlc_siteHasPolicy";

	internal XmlDocument m_xmlPolicy;

	private XmlNamespaceManager m_nsmgr;

	private SPSite m_site;

	internal SPContentType m_ct;

	private SPFile m_file;

	private PolicyItemCollection m_items;

	/// <summary>Reserved for internal use.</summary>
	public static string ExemptFieldInternalName => "_dlc_Exempt";

	internal SPSite Site => m_site;

	private XmlNamespaceManager NamespaceManager
	{
		get
		{
			if (m_nsmgr == null)
			{
				m_nsmgr = new XmlNamespaceManager(m_xmlPolicy.NameTable);
				m_nsmgr.AddNamespace("p", "office.server.policy");
			}
			return m_nsmgr;
		}
	}

	/// <summary>Gets the GUID of the policy.</summary>
	/// <returns>A string that represents the policy GUID.</returns>
	public string Id => m_xmlPolicy.SelectSingleNode("p:Policy", NamespaceManager).Attributes["id"].Value;

	/// <summary>Reserved for internal use.</summary>
	public bool BlockPreview
	{
		get
		{
			XmlNode xmlNode = m_xmlPolicy.SelectSingleNode("descendant::p:PolicyItem[@BlockPreview='true']", NamespaceManager);
			if (xmlNode != null)
			{
				return true;
			}
			return false;
		}
	}

	/// <summary>Reserved for internal use.</summary>
	public bool IsLocal
	{
		get
		{
			XmlAttribute xmlAttribute = m_xmlPolicy.SelectSingleNode("p:Policy", NamespaceManager).Attributes["local"];
			if (xmlAttribute != null)
			{
				return bool.Parse(xmlAttribute.Value);
			}
			return true;
		}
	}

	/// <summary>Gets or sets the policy name that is displayed in the Microsoft SharePoint Server 2010 interface.</summary>
	/// <returns>A string that represents the policy name that is displayed in the SharePoint Server 2010 interface.</returns>
	public string Name
	{
		get
		{
			return m_xmlPolicy.SelectSingleNode("descendant::p:Name", NamespaceManager)?.InnerText;
		}
		set
		{
			XmlNode xmlNode = m_xmlPolicy.SelectSingleNode("descendant::p:Name", NamespaceManager);
			if (xmlNode == null)
			{
				xmlNode = m_xmlPolicy.CreateNode(XmlNodeType.Element, "p", "Name", "office.server.policy");
				m_xmlPolicy.DocumentElement.AppendChild(xmlNode);
			}
			xmlNode.InnerText = (string.IsNullOrEmpty(value) ? "" : value);
		}
	}

	/// <summary>Gets or sets the long description of the information management policy.</summary>
	/// <returns>A string that represents the long description of the information management policy.</returns>
	public string Statement
	{
		get
		{
			return m_xmlPolicy.SelectSingleNode("descendant::p:Statement", NamespaceManager)?.InnerText;
		}
		set
		{
			XmlNode xmlNode = m_xmlPolicy.SelectSingleNode("descendant::p:Statement", NamespaceManager);
			if (xmlNode == null)
			{
				xmlNode = m_xmlPolicy.CreateNode(XmlNodeType.Element, "p", "Statement", "office.server.policy");
				m_xmlPolicy.DocumentElement.AppendChild(xmlNode);
			}
			xmlNode.InnerText = (string.IsNullOrEmpty(value) ? "" : value);
		}
	}

	/// <summary>Gets or sets a concise description of the information management policy.</summary>
	/// <returns>A string that represents the policy description.</returns>
	public string Description
	{
		get
		{
			return m_xmlPolicy.SelectSingleNode("descendant::p:Description", NamespaceManager)?.InnerText;
		}
		set
		{
			XmlNode xmlNode = m_xmlPolicy.SelectSingleNode("descendant::p:Description", NamespaceManager);
			if (xmlNode == null)
			{
				xmlNode = m_xmlPolicy.CreateNode(XmlNodeType.Element, "p", "Description", "office.server.policy");
				m_xmlPolicy.DocumentElement.AppendChild(xmlNode);
			}
			xmlNode.InnerText = (string.IsNullOrEmpty(value) ? "" : value);
		}
	}

	/// <summary>The collection of policy items included in this information policy.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.RecordsManagement.InformationPolicy.PolicyItemCollection" /> object that represents the policy items included in this information policy.</returns>
	public PolicyItemCollection Items
	{
		get
		{
			if (m_items == null)
			{
				m_items = new PolicyItemCollection(this);
			}
			return m_items;
		}
	}

	/// <summary>Gets the user name of the last person to modify this information policy.</summary>
	/// <returns>A string that represents the user name of the last person to modify this information policy.</returns>
	public string ModifiedBy
	{
		get
		{
			SPUser fileModifiedBy = Utility.GetFileModifiedBy(m_file);
			if (fileModifiedBy == null)
			{
				return string.Empty;
			}
			return fileModifiedBy.Name;
		}
	}

	/// <summary>Gets the time and date when this information policy was last modified.</summary>
	/// <returns>A DateTime object that represents the time and date when this information policy was last modified.</returns>
	public DateTime ModifiedDate => m_file.TimeLastModified;

	/// <summary>Reserved for internal use.</summary>
	public void Dispose()
	{
	}

	private static string GetContentTypePolicyXml(SPContentType ct)
	{
		return ct?.XmlDocuments["office.server.policy"];
	}

	/// <summary>Gets the information policy for the specified content type.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.RecordsManagement.InformationPolicy.Policy" /> object that represent the information policy for the content type.</returns>
	/// <param name="ct">The content type for which to get the information policy.</param>
	public static Policy GetPolicy(SPContentType ct)
	{
		return GetPolicy(ct, overwriteStaleSiteCollectionPolicy: true);
	}

	internal static Policy GetPolicy(SPContentType ct, bool overwriteStaleSiteCollectionPolicy)
	{
		string contentTypePolicyXml = GetContentTypePolicyXml(ct);
		if (string.IsNullOrEmpty(contentTypePolicyXml))
		{
			return null;
		}
		SPSite site = ct.ParentWeb.Site;
		Policy policy = new Policy(site, contentTypePolicyXml, ct);
		if (overwriteStaleSiteCollectionPolicy && !policy.IsLocal && SecurityUtilities.DoesUserHaveAccessToRootwebProperties(site))
		{
			Policy siteCollectionPolicy = GetSiteCollectionPolicy(site, policy.Id);
			if (siteCollectionPolicy == null)
			{
				return null;
			}
		}
		return policy;
	}

	internal static Policy GetSiteCollectionPolicy(SPSite site, string policyId)
	{
		PolicyCatalog policyCatalog = new PolicyCatalog(site);
		PolicyCollection policyList = policyCatalog.PolicyList;
		foreach (Policy item in policyList)
		{
			if (item.Id == policyId)
			{
				return item;
			}
		}
		return null;
	}

	/// <summary>Gets whether the specified content type inherits its information policy from a site policy, or has an information policy created for that content type.</summary>
	/// <returns>true if the content type inherits its information policy from a site policy; false if the information policy was created directly on the content type.</returns>
	/// <param name="ct">The content type for which to determine whether its information policy inherits from a site policy.</param>
	public static bool InheritsPolicy(SPContentType ct)
	{
		return InheritsPolicy(ct, overwriteStaleSiteCollectionPolicy: true);
	}

	internal static bool InheritsPolicy(SPContentType ct, bool overwriteStaleSiteCollectionPolicy)
	{
		Policy parentPolicy;
		return InheritsPolicy(ct, out parentPolicy, overwriteStaleSiteCollectionPolicy);
	}

	internal static bool InheritsPolicy(SPContentType ct, out Policy parentPolicy)
	{
		return InheritsPolicy(ct, out parentPolicy, overwriteStaleSiteCollectionPolicy: true);
	}

	internal static bool InheritsPolicy(SPContentType ct, out Policy parentPolicy, bool overwriteStaleSiteCollectionPolicy)
	{
		parentPolicy = null;
		if (ct == null)
		{
			return false;
		}
		SPContentType sPContentType = null;
		sPContentType = ct.Parent;
		while (sPContentType != null && (sPContentType.Sealed || sPContentType.ReadOnly) && parentPolicy == null && sPContentType != sPContentType.Parent)
		{
			parentPolicy = GetPolicy(sPContentType, overwriteStaleSiteCollectionPolicy);
			sPContentType = sPContentType.Parent;
		}
		if (parentPolicy == null)
		{
			parentPolicy = GetPolicy(sPContentType, overwriteStaleSiteCollectionPolicy);
		}
		return parentPolicy != null;
	}

	internal static SPContentType FindPolicyParent(SPContentType ct)
	{
		SPContentType sPContentType = ct;
		Policy parentPolicy;
		while (InheritsPolicy(sPContentType, out parentPolicy))
		{
			sPContentType = parentPolicy.m_ct;
		}
		return sPContentType;
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="ct"></param>
	public static bool CanHavePolicy(SPContentType ct)
	{
		if (ct == null)
		{
			throw new ArgumentNullException("ct");
		}
		return true;
	}

	/// <summary>Creates an information policy in the specified content type.</summary>
	/// <param name="ct">The content type in which to create the information policy.</param>
	/// <param name="globalPolicy">The site information policy to copy into the specified content type.</param>
	public static void CreatePolicy(SPContentType ct, Policy globalPolicy)
	{
		if (ct == null)
		{
			throw new ArgumentNullException("ct");
		}
		if (!CanHavePolicy(ct))
		{
			throw new InvalidOperationException(Utility.GetResourceString(PolicyResourceManager.Ids.NoPolicyOnThisCT));
		}
		if (GetPolicy(ct) != null)
		{
			throw new InvalidOperationException(Utility.GetResourceString(PolicyResourceManager.Ids.NoNewPolicyOnCTWithPolicy));
		}
		string text = ((globalPolicy == null) ? "" : globalPolicy.Id);
		string text2 = "<p:Policy xmlns:p='office.server.policy' id='" + text + "'" + ((globalPolicy == null) ? " local='true'" : " local='false'") + " />";
		using Policy policy = new Policy(ct.ParentWeb.Site, text2, ct);
		if (globalPolicy == null)
		{
			policy.Name = ct.Name;
			policy.Description = string.Empty;
			policy.Statement = string.Empty;
			policy.Update();
		}
		else
		{
			policy.Name = globalPolicy.Name;
			policy.Description = globalPolicy.Description;
			policy.Statement = globalPolicy.Statement;
			policy.Update();
			foreach (PolicyItem item in globalPolicy.Items)
			{
				policy.Items.Add(item.Id, item.CustomData);
			}
		}
		if (EnsurePolicyFields(ct))
		{
			UpdateContentTypeForPolicy(ct);
		}
		MarkAsHavingPolicy(ct);
		if (ct.ParentList == null)
		{
			Utility.WriteAuditEventUnlimitedData(ct.ParentWeb.Audit, PolicyResourceManager.Ids.AuditEvent_PolicyCreated, PolicyResourceManager.Ids.AuditSource_Policy, string.Format(CultureInfo.InvariantCulture, "<data ContentTypeId='{0}' ContentTypeName='{1}'>{2}</data>", new object[3] { ct.Id, ct.Name, text2 }));
		}
		else
		{
			Utility.WriteAuditEventUnlimitedData(ct.ParentList.Audit, PolicyResourceManager.Ids.AuditEvent_PolicyCreated, PolicyResourceManager.Ids.AuditSource_Policy, string.Format(CultureInfo.InvariantCulture, "<data ContentTypeId='{0}' ContentTypeName='{1}'>{2}</data>", new object[3] { ct.Id, ct.Name, text2 }));
		}
	}

	/// <summary>Removes the information policy from the specified content type.</summary>
	/// <param name="ct">The content type from which to remove the information policy.</param>
	public static void DeletePolicy(SPContentType ct)
	{
		if (ct == null)
		{
			throw new ArgumentException();
		}
		Policy policy = GetPolicy(ct, overwriteStaleSiteCollectionPolicy: false);
		if (policy == null)
		{
			throw new InvalidOperationException("Object does not have a policy.");
		}
		int count = policy.Items.Count;
		for (int num = count - 1; num >= 0; num--)
		{
			policy.Items.Delete(policy.Items[num].Id);
		}
		ct.FieldLinks.Delete(FieldId.ExemptFromPolicy);
		ct.XmlDocuments.Delete("office.server.policy");
		UpdateContentTypeForPolicy(ct);
		if (ct.ParentList == null)
		{
			Utility.WriteAuditEventUnlimitedData(ct.ParentWeb.Audit, PolicyResourceManager.Ids.AuditEvent_PolicyDeleted, PolicyResourceManager.Ids.AuditSource_Policy, string.Format(CultureInfo.InvariantCulture, "<data ContentTypeId='{0}' ContentTypeName='{1}'>{2}</data>", new object[3]
			{
				ct.Id,
				ct.Name,
				policy.m_xmlPolicy.OuterXml
			}));
		}
		else
		{
			Utility.WriteAuditEventUnlimitedData(ct.ParentList.Audit, PolicyResourceManager.Ids.AuditEvent_PolicyDeleted, PolicyResourceManager.Ids.AuditSource_Policy, string.Format(CultureInfo.InvariantCulture, "<data ContentTypeId='{0}' ContentTypeName='{1}'>{2}</data>", new object[3]
			{
				ct.Id,
				ct.Name,
				policy.m_xmlPolicy.OuterXml
			}));
		}
	}

	internal Policy(SPSite site, string strXmlPolicy, SPContentType ct)
	{
		LoadFromXml(strXmlPolicy);
		m_site = site;
		m_ct = ct;
	}

	internal Policy(SPSite site, SPFile tempStorage, SPContentType ct)
	{
		UTF8Encoding uTF8Encoding = new UTF8Encoding();
		string strXmlPolicy = uTF8Encoding.GetString(tempStorage.OpenBinary());
		LoadFromXml(strXmlPolicy);
		m_file = tempStorage;
		m_site = site;
		m_ct = ct;
	}

	private void LoadFromXml(string strXmlPolicy)
	{
		m_xmlPolicy = new XmlDocument();
		Microsoft.Office.DocumentManagement.CommonUtility.LoadXmlString(m_xmlPolicy, strXmlPolicy);
		if (!string.Equals(m_xmlPolicy.DocumentElement.NamespaceURI, "office.server.policy", StringComparison.Ordinal) && string.IsNullOrEmpty(m_xmlPolicy.DocumentElement.Prefix))
		{
			m_xmlPolicy.DocumentElement.SetAttribute("xmlns", "office.server.policy");
			Microsoft.Office.DocumentManagement.CommonUtility.LoadXmlString(m_xmlPolicy, m_xmlPolicy.OuterXml);
		}
	}

	internal void SetLocal(bool bLocal)
	{
		XmlAttribute xmlAttribute = m_xmlPolicy.SelectSingleNode("p:Policy", NamespaceManager).Attributes["local"];
		if (xmlAttribute == null)
		{
			xmlAttribute = m_xmlPolicy.CreateAttribute("local");
			m_xmlPolicy.DocumentElement.Attributes.Append(xmlAttribute);
		}
		xmlAttribute.Value = (bLocal ? bool.TrueString : bool.FalseString).ToLower(CultureInfo.InvariantCulture);
	}

	private static void UpdateContentTypeForPolicy(SPContentType ct)
	{
		if (ct == null)
		{
			throw new ArgumentNullException("ct");
		}
		ct.UpdateIncludingSealedAndReadOnly(ct.ParentList == null);
	}

	/// <summary>Writes the changes made to the policy back to the SharePoint content database.</summary>
	public void Update()
	{
		if (m_file == null)
		{
			if (InheritsPolicy(m_ct))
			{
				throw new InvalidOperationException("Policy cannot be updated because the parent content type has a policy.");
			}
			m_ct.XmlDocuments.Delete("office.server.policy");
			m_ct.XmlDocuments.Add(m_xmlPolicy);
			UpdateContentTypeForPolicy(m_ct);
			if (m_ct.ParentList == null)
			{
				Utility.WriteAuditEventUnlimitedData(m_ct.ParentWeb.Audit, PolicyResourceManager.Ids.AuditEvent_PolicyChanged, PolicyResourceManager.Ids.AuditSource_Policy, string.Format(CultureInfo.InvariantCulture, "<data ContentTypeId='{0}' ContentTypeName='{1}'>{2}</data>", new object[3] { m_ct.Id, m_ct.Name, m_xmlPolicy.OuterXml }));
			}
			else
			{
				Utility.WriteAuditEventUnlimitedData(m_ct.ParentList.Audit, PolicyResourceManager.Ids.AuditEvent_PolicyChanged, PolicyResourceManager.Ids.AuditSource_Policy, string.Format(CultureInfo.InvariantCulture, "<data ContentTypeId='{0}' ContentTypeName='{1}'>{2}</data>", new object[3] { m_ct.Id, m_ct.Name, m_xmlPolicy.OuterXml }));
			}
		}
		else
		{
			UTF8Encoding uTF8Encoding = new UTF8Encoding();
			m_file.SaveBinary(uTF8Encoding.GetBytes(m_xmlPolicy.OuterXml));
			Utility.WriteAuditEventUnlimitedData(m_file.ParentFolder.ParentWeb.Site.Audit, PolicyResourceManager.Ids.AuditEvent_PolicyTemplateChanged, PolicyResourceManager.Ids.AuditSource_Policy, string.Format(CultureInfo.InvariantCulture, "<data>{0}</data>", new object[1] { m_xmlPolicy.OuterXml }));
		}
	}

	/// <summary>Creates an XML rendering of the information policy.</summary>
	/// <returns>An XmlDocument object that represents the information policy in XML format.</returns>
	public XmlDocument Export()
	{
		return (XmlDocument)m_xmlPolicy.Clone();
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="site">Reserved for internal use.</param>
	[Obsolete("This method is intended for internal use")]
	public static void ProcessChanges(SPSite site)
	{
		ProcessChanges(null, site);
	}

	internal static void ProcessChanges(ContentIterator ci, SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (!HasPolicy(site))
		{
			ULS.SendTraceTag(1633775415u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Policy Update: Skipping policy update for site {0} because it is not using policy.", site.Url);
			return;
		}
		int pmh = PolicyUpdatesJobDefinition.PerfmonManager.PerfmonGetInstance(site.WebApplication.Id);
		SPExecutionTimeCounter executionTimeCounter = null;
		if (SPMonitoredScope.Current != null)
		{
			executionTimeCounter = SPMonitoredScope.Current.GetMonitor<SPExecutionTimeCounter>();
		}
		else
		{
			ULS.SendTraceTag(1647927919u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Policy Update: No monitored scope was found. Counters will not be updated");
		}
		if (ci == null)
		{
			ci = new ContentIterator();
		}
		PolicyCatalog policyCatalog = new PolicyCatalog(site);
		Hashtable globalPolicies = ProcessGlobalPolicies(ci, site, policyCatalog.PolicyList, pmh, executionTimeCounter);
		bool bListPolicyFeatureEnabled = ListPolicySettings.IsListPolicyFeatureEnabled(site);
		ci.ProcessSite(site, delegate(SPWeb web)
		{
			ProcessWeb(ci, site, web, globalPolicies, pmh, executionTimeCounter, bListPolicyFeatureEnabled);
		}, delegate(SPWeb web, Exception e)
		{
			ULSEvent.eventDlcPolUpdProcessingFailedWeb_ss.Send(web.Url, e.ToString());
			return false;
		});
		ListPolicySettings.SaveListPolicyFeatureStatus(site, bListPolicyFeatureEnabled);
	}

	private static Hashtable ProcessGlobalPolicies(ContentIterator ci, SPSite site, PolicyCollection policyList, int pmh, SPExecutionTimeCounter executionTimeCounter)
	{
		Hashtable hashtable = new Hashtable();
		foreach (Policy policy in policyList)
		{
			hashtable.Add(policy.Id, policy);
			policy.ProcessPolicyItemChanges(ci, site, bForceProcessRetention: false, skipRetention: false, pmh, executionTimeCounter);
		}
		return hashtable;
	}

	private static void ProcessWeb(ContentIterator ci, SPSite site, SPWeb web, Hashtable globalPolicies, int pmh, SPExecutionTimeCounter executionTimeCounter, bool bListPolicyFeatureEnabled)
	{
		if (!HasPolicy(web))
		{
			ULS.SendTraceTag(1633775416u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Policy Update: Skipping policy update for web {0} because it is not using policy.", web.Url);
			return;
		}
		ULS.SendTraceTag(1633775417u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Processing policy updates for web {0}.", web.Url);
		foreach (SPContentType contentType in web.ContentTypes)
		{
			Policy policy = GetPolicy(contentType, overwriteStaleSiteCollectionPolicy: false);
			if (policy != null)
			{
				if (!policy.IsLocal && !globalPolicies.ContainsKey(policy.Id) && !InheritsPolicy(contentType, overwriteStaleSiteCollectionPolicy: false))
				{
					DeletePolicy(contentType);
					ProcessChangesForDeletedPolicy(site, contentType);
				}
				else
				{
					policy.ProcessPolicyItemChanges(ci, site, bForceProcessRetention: false, skipRetention: false, pmh, executionTimeCounter);
				}
			}
			else
			{
				ProcessChangesForDeletedPolicy(site, contentType);
			}
		}
		ci.ProcessLists(web.Lists, delegate(SPList list)
		{
			ProcessList(ci, site, list, web, bListPolicyFeatureEnabled, pmh, executionTimeCounter);
		}, delegate(SPList list, Exception e)
		{
			ULSEvent.eventDlcPolUpdProcessingFailedList_sss.Send(web.Url, list.Title, e.ToString());
			return false;
		});
	}

	private static void ProcessList(ContentIterator ci, SPSite site, SPList list, SPWeb web, bool bListPolicyFeatureEnabled, int pmh, SPExecutionTimeCounter executionTimeCounter)
	{
		ULS.SendTraceTag(1633775664u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Policy Update: Processing policy updates for list {0} on web {1}.", list.Title, web.Url);
		ListPolicySettings listPolicySettings = new ListPolicySettings(list);
		bool flag = (bListPolicyFeatureEnabled || PreservationSiteEventReceiver.IsPreservationList(list)) && listPolicySettings.UseListPolicy;
		if (SPListComplianceItemContainer.HasMarkedPolicy(list))
		{
			ULS.SendTraceTag(4206804u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Policy Update: Skip Processing policy updates for list {0} on web {1} since Site Level Policy is enabled.", list.Title, web.Url);
			return;
		}
		if ((ListHasContentTypePolicy(list) || (flag && listPolicySettings.ListHasPolicy)) && ContentIterator.EnsureContentTypeIndexed(list) == false)
		{
			ULS.SendTraceTag(1647323u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Policy Update: Skipping processing of policy updates for list {0} on web {1} because the content type id field could not be indexed.", list.Title, web.Url);
		}
		foreach (SPContentType contentType in list.ContentTypes)
		{
			Policy policy = GetPolicy(contentType, overwriteStaleSiteCollectionPolicy: false);
			if (policy != null)
			{
				policy.ProcessPolicyItemChanges(ci, site, !flag && listPolicySettings.ListPolicySystemSetting, flag, pmh, executionTimeCounter);
			}
			else
			{
				ProcessChangesForDeletedPolicy(site, contentType);
			}
		}
		if (flag)
		{
			bool flag2 = false;
			foreach (SPContentType contentType2 in list.ContentTypes)
			{
				if (ListPolicySettings.CanItemsOfThisContentTypeExpire(contentType2))
				{
					flag2 = Expiration.EnsureRetentionFields(contentType2);
					if (flag2)
					{
						UpdateContentTypeForPolicy(contentType2);
					}
				}
			}
			Expiration.Register(list);
			listPolicySettings.PerfMonHandle = pmh;
			listPolicySettings.ExecutionCounter = executionTimeCounter;
			listPolicySettings.ProcessChanges(ci, !listPolicySettings.ListPolicySystemSetting || flag2);
			ULS.SendTraceTag(1630828649u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Policy Update: Update Timer Job: {0} items were updated in list (uses Location Based Policy) {1} in web {2}", listPolicySettings.ItemsProcessed.ToString(NumberFormatInfo.InvariantInfo), list.Title, web.Url);
		}
		listPolicySettings.ListPolicySystemSetting = flag;
		listPolicySettings.Update();
	}

	[Obsolete("This method is intended for internal use")]
	public void ProcessChangesForDeletedGlobalPolicyItem(SPSite site, string featureId)
	{
		Microsoft.Office.Server.Utilities.CommonUtility.ConfirmNotNull(site, "site");
		if (string.IsNullOrEmpty(featureId) || m_ct != null)
		{
			return;
		}
		ContentIterator ci = new ContentIterator();
		ci.ProcessSite(site, delegate(SPWeb web)
		{
			foreach (SPContentType contentType in web.ContentTypes)
			{
				if (!InheritsPolicy(contentType))
				{
					Policy policy = GetPolicy(contentType, overwriteStaleSiteCollectionPolicy: false);
					if (policy != null && !policy.IsLocal && policy.Id == Id)
					{
						policy.Items.Delete(featureId);
					}
				}
			}
			ci.ProcessLists(web.Lists, delegate(SPList list)
			{
				foreach (SPContentType contentType2 in list.ContentTypes)
				{
					if (!InheritsPolicy(contentType2))
					{
						Policy policy2 = GetPolicy(contentType2, overwriteStaleSiteCollectionPolicy: false);
						if (policy2 != null && !policy2.IsLocal && policy2.Id == Id)
						{
							policy2.Items.Delete(featureId);
						}
					}
				}
			}, delegate(SPList list, Exception e)
			{
				ULSEvent.eventDlcPolUpdProcessingFailedList_sss.Send(web.Url, list.Title, e.ToString());
				return false;
			});
		}, delegate(SPWeb web, Exception e)
		{
			ULSEvent.eventDlcPolUpdProcessingFailedWeb_ss.Send(web.Url, e.ToString());
			return false;
		});
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="site">Reserved for internal use.</param>
	/// <param name="ct">Reserved for internal use.</param>
	[Obsolete("This method is intended for internal use")]
	public static void ProcessChangesForDeletedPolicy(SPSite site, SPContentType ct)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (ct == null)
		{
			throw new ArgumentNullException("ct");
		}
		PolicyDirtyItemCollection policyDirtyItemCollection = new PolicyDirtyItemCollection(ct);
		if (!policyDirtyItemCollection.Init(bCreateIfEmpty: false))
		{
			return;
		}
		for (int num = policyDirtyItemCollection.Count - 1; num >= 0; num--)
		{
			string text = policyDirtyItemCollection[num];
			try
			{
				DirtyItemOp dirtyItemOp = policyDirtyItemCollection[text];
				DirtyItemOp dirtyItemOp2 = dirtyItemOp;
				if (dirtyItemOp2 == DirtyItemOp.Delete)
				{
					ProcessItemChangesForDeletedPolicy(site, ct, text);
				}
			}
			catch (Exception ex)
			{
				ULSEvent.eventDlcPolUpdProcessingFailedSiteDelPolicy_sss.Send(site.Url, text, ex.ToString());
				continue;
			}
			policyDirtyItemCollection.DeleteItem(text);
		}
		policyDirtyItemCollection.Update();
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="site">Reserved for internal use.</param>
	/// <param name="ct">Reserved for internal use.</param>
	/// <param name="featureId">Reserved for internal use.</param>
	[Obsolete("This method is intended for internal use")]
	public static void ProcessItemChangesForDeletedPolicy(SPSite site, SPContentType ct, string featureId)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (ct == null)
		{
			throw new ArgumentNullException("ct");
		}
		if (string.IsNullOrEmpty(featureId))
		{
			throw new ArgumentNullException("featureId");
		}
		PolicyFeature feature = null;
		IPolicyFeature policyFeature = null;
		try
		{
			policyFeature = PolicyFeature.GetPolicyFeatureImplementation(featureId, out feature);
		}
		catch (Exception ex)
		{
			ULSEvent.eventDlcPolUpdProcessingFailedSiteDelPolicy_sss.Send(site.Url, featureId, ex.ToString());
			return;
		}
		if (ct.ParentList != null)
		{
			ProcessDeletedPolicyChangesForListCT(featureId, policyFeature, site, ct.ParentList, ct);
		}
		else if (!InheritsPolicy(ct))
		{
			PolicyItem.PushDownPolicyChanges(ct, featureId, bOnDelete: true);
		}
	}

	internal static bool EnsurePolicyFields(SPContentType ct)
	{
		if (ct == null)
		{
			return false;
		}
		bool result = false;
		if (ct.FieldLinks[FieldId.ExemptFromPolicy] == null)
		{
			ct.FieldLinks.Add(new SPFieldLink(ct.ParentWeb.AvailableFields[FieldId.ExemptFromPolicy]));
			result = true;
		}
		return result;
	}

	private static void ProcessDeletedPolicyChangesForListCT(string featureId, IPolicyFeature policyFeature, SPSite site, SPList list, SPContentType ct)
	{
		ULS.SendTraceTag(1633775665u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Policy Update: Removing policy feature {0} for list {1} on web {2}.", featureId, list.Title, list.ParentWeb.Url);
		string strQuery = ContentIterator.ItemsOfContentTypeQuery(ct.Name);
		ContentIterator ci = new ContentIterator();
		ci.ProcessListItems(list, strQuery, fRecursive: true, delegate(SPListItemCollection items)
		{
			ci.ProcessItems(items, delegate(SPListItem listItem)
			{
				ULS.SendTraceTag(1633775666u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Removing policy feature {0} for item {1} on web {2}.", featureId, listItem.Url, listItem.Web.Url);
				if (!policyFeature.ProcessListItemOnRemove(site, listItem))
				{
					ULS.SendTraceTag(1718235444u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Policy CI cancelled when removing policy feature {0} for item {1} on web {2}, because policy feature does not process list item on remove.", featureId, listItem.Url, listItem.Web.Url);
					ci.Cancel = true;
				}
			}, null);
		}, null);
	}

	internal void ProcessPolicyItemChanges(ContentIterator ci, SPSite site, bool bForceProcessRetention, bool skipRetention, int pmh, SPExecutionTimeCounter executionTimeCounter)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (!HasPolicy(site))
		{
			return;
		}
		ULS.SendTraceTag(1633775667u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Policy update processing has started for policy {0} ({1}) on site {2}", Name, Id, site.Url);
		PolicyDirtyItemCollection policyDirtyItemCollection = new PolicyDirtyItemCollection(this);
		if (!policyDirtyItemCollection.Init(bForceProcessRetention))
		{
			return;
		}
		if (bForceProcessRetention)
		{
			policyDirtyItemCollection.AddItem(Expiration.PolicyId, DirtyItemOp.Change);
		}
		for (int num = policyDirtyItemCollection.Count - 1; num >= 0; num--)
		{
			string text = policyDirtyItemCollection[num];
			DirtyItemOp dirtyItemOp = policyDirtyItemCollection[text];
			PolicyItem policyItem = Items[text];
			bool flag = dirtyItemOp == DirtyItemOp.Delete;
			ULS.SendTraceTag(1633775668u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Policy update processing has started for policy {0} ({1}) on site {2}: policy feature {3}, operation {4}.", Name, Id, site.Url, text, dirtyItemOp);
			if (policyItem != null && policyItem.Id == Expiration.PolicyId && skipRetention)
			{
				continue;
			}
			try
			{
				if (flag)
				{
					if (m_ct == null)
					{
						ProcessChangesForDeletedGlobalPolicyItem(site, text);
					}
					else
					{
						ProcessItemChangesForDeletedPolicy(site, m_ct, text);
					}
				}
				else if (dirtyItemOp != DirtyItemOp.None)
				{
					policyItem.ProcessChanges(flag, pmh, executionTimeCounter);
				}
			}
			catch (Exception ex)
			{
				ULSEvent.eventDlcPolicyUpdateFailed_ssssss.Send(Name, Id, site.Url, text, dirtyItemOp.ToString(), ex.ToString());
				continue;
			}
			policyDirtyItemCollection.DeleteItem(text);
			if (ci.ShouldCancel(IterationGranularity.List))
			{
				ULS.SendTraceTag(1664579706u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Policy update job was paused. Completed processing policy item {0} in site {1} for content type {2}", text, site.Url, (m_ct == null) ? string.Empty : m_ct.Name);
				break;
			}
		}
		policyDirtyItemCollection.Update();
	}

	/// <summary>Validates the specified XML information policy definition.</summary>
	/// <param name="xmlManifest">The XML information policy definition to validate.</param>
	public static void ValidateManifest(string xmlManifest)
	{
		StringReader input = new StringReader("<xsd:schema xmlns:xsd='http://www.w3.org/2001/XMLSchema' xmlns='office.server.policy' elementFormDefault='qualified' targetNamespace='office.server.policy'><xsd:element name='Policy' type='policy' /><xsd:complexType name='policy'><xsd:sequence><xsd:element name='Name' type='xsd:string' /><xsd:element name='Description' type='xsd:string' minOccurs='0' /><xsd:element name='Statement' type='xsd:string' minOccurs='0' /><xsd:element name='PolicyItems' type='policyItems' minOccurs='0' /></xsd:sequence><xsd:attribute name='id' type='xsd:string' use='required' /><xsd:attribute name='local' type='xsd:boolean' /></xsd:complexType><xsd:complexType name='policyItems'><xsd:sequence><xsd:element name='PolicyItem' type='policyItem' minOccurs='0' maxOccurs='unbounded' /></xsd:sequence></xsd:complexType><xsd:complexType name='policyItem'><xsd:sequence><xsd:element name='Name' type='xsd:string' /><xsd:element name='Statement' type='xsd:string' minOccurs='0' /><xsd:element name='Description' type='xsd:string' minOccurs='0' /><xsd:element name='CustomData' type='customData' minOccurs='0' /></xsd:sequence><xsd:attribute name='featureId' type='xsd:string' use='required' /><xsd:attribute name='BlockPreview' type='xsd:boolean'  /><xsd:attribute name='UniqueId' type='xsd:string'  /></xsd:complexType><xsd:complexType name='customData'><xsd:sequence><xsd:any processContents='skip' minOccurs='0' maxOccurs='unbounded' /></xsd:sequence></xsd:complexType></xsd:schema>");
		XmlTextReader xmlTextReader = new XmlTextReader(input);
		xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
		XmlSchema schema = XmlSchema.Read(xmlTextReader, null);
		XmlSchemaSet xmlSchemaSet = new XmlSchemaSet();
		xmlSchemaSet.Add(schema);
		xmlSchemaSet.Compile();
		XmlReaderSettings xmlReaderSettings = new XmlReaderSettings();
		xmlReaderSettings.Schemas = xmlSchemaSet;
		xmlReaderSettings.ValidationType = ValidationType.Schema;
		StringReader input2 = new StringReader(xmlManifest);
		XmlTextReader xmlTextReader2 = new XmlTextReader(input2);
		xmlTextReader2.DtdProcessing = DtdProcessing.Prohibit;
		XmlReader xmlReader = XmlReader.Create(xmlTextReader2, xmlReaderSettings);
		try
		{
			XmlDocument xmlDocument = new XmlDocument();
			xmlDocument.Load(xmlReader);
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(xmlDocument.NameTable);
			xmlNamespaceManager.AddNamespace("p", "office.server.policy");
			xmlNamespaceManager.AddNamespace("", "office.server.policy");
			XmlNode xmlNode = xmlDocument.SelectSingleNode("p:Policy", xmlNamespaceManager);
			if (xmlNode == null)
			{
				throw new XmlSchemaValidationException("Namespace required");
			}
		}
		catch
		{
			xmlTextReader.Close();
			xmlReader.Close();
			throw;
		}
		xmlTextReader.Close();
		xmlReader.Close();
	}

	internal static bool SetExemptionInternal(ref SPListItem item)
	{
		if (item == null)
		{
			throw new ArgumentException();
		}
		if (!IsItemExempt(item))
		{
			if (item.File != null && item.File.CheckOutType != SPFile.SPCheckOutType.None)
			{
				throw new ArgumentException(Utility.GetResourceString(PolicyResourceManager.Ids.PolicyExemptionItemCheckedOut));
			}
			if (item.ParentList.Fields.ContainsField(Expiration.ExpirationDateSavedFieldInternalName) && item[Expiration.ExpirationDateFieldInternalName] != null && (!Hold.IsHoldEnabled(item.ParentList) || !Hold.IsItemOnHold(item)))
			{
				item[Expiration.ExpirationDateSavedFieldInternalName] = item[Expiration.ExpirationDateFieldInternalName];
				item[Expiration.ExpirationDateFieldInternalName] = null;
			}
			item[ExemptFieldInternalName] = true;
			return true;
		}
		return false;
	}

	internal static bool RemoveExemptionInternal(ref SPListItem item)
	{
		if (item == null)
		{
			throw new ArgumentException();
		}
		if (IsItemExempt(item))
		{
			if (item.File != null && item.File.CheckOutType != SPFile.SPCheckOutType.None)
			{
				throw new ArgumentException(Utility.GetResourceString(PolicyResourceManager.Ids.PolicyExemptionItemCheckedOut));
			}
			if (item.ParentList.Fields.ContainsField(Expiration.ExpirationDateSavedFieldInternalName) && item[Expiration.ExpirationDateSavedFieldInternalName] != null && (!Hold.IsHoldEnabled(item.ParentList) || !Hold.IsItemOnHold(item)))
			{
				item[Expiration.ExpirationDateFieldInternalName] = item[Expiration.ExpirationDateSavedFieldInternalName];
				item[Expiration.ExpirationDateSavedFieldInternalName] = null;
			}
			item[ExemptFieldInternalName] = null;
			return true;
		}
		return false;
	}

	/// <summary>Makes the specified list item exempt from the information policy applied to it.</summary>
	/// <param name="item">The list item to make exempt from the information policy applied to it.</param>
	public static void SetExemption(SPListItem item)
	{
		if (item == null)
		{
			throw new ArgumentException();
		}
		item.CheckPermissions(SPBasePermissions.ManageLists);
		if (SetExemptionInternal(ref item))
		{
			item.SystemUpdate();
			Utility.WriteAuditEvent(item.Audit, PolicyResourceManager.Ids.AuditEvent_PolicyExemptionApplied, PolicyResourceManager.Ids.AuditSource_Policy, string.Empty);
		}
	}

	/// <summary>Removes the information policy exemption from the specified list item.</summary>
	/// <param name="item">The list item from which to remove the information policy exemption.</param>
	public static void RemoveExemption(SPListItem item)
	{
		if (item == null)
		{
			throw new ArgumentException();
		}
		item.CheckPermissions(SPBasePermissions.ManageLists);
		if (RemoveExemptionInternal(ref item))
		{
			item.SystemUpdate();
			Utility.WriteAuditEvent(item.Audit, PolicyResourceManager.Ids.AuditEvent_PolicyExemptionRemoved, PolicyResourceManager.Ids.AuditSource_Policy, string.Empty);
		}
	}

	/// <summary>Gets whether the specified list item is exempt from the information policy applied to it.</summary>
	/// <returns>true if the specified list item is exempt from the information policy applied to it; false if it is not.</returns>
	/// <param name="item">The list item.</param>
	public static bool IsItemExempt(SPListItem item)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		object obj = item[ExemptFieldInternalName];
		if (obj != null)
		{
			if (obj is bool)
			{
				return (bool)obj;
			}
			return "1" == obj.ToString();
		}
		return false;
	}

	internal static bool HasPolicy(SPWeb web)
	{
		return true;
	}

	internal static bool HasPolicy(SPSite site)
	{
		object obj = site.RootWeb.Properties["dlc_siteHasPolicy"];
		if (obj != null)
		{
			return 0 == CaseInsensitiveComparer.DefaultInvariant.Compare(bool.TrueString, obj);
		}
		return false;
	}

	private static bool ListHasContentTypePolicy(SPList list)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		foreach (SPContentType contentType in list.ContentTypes)
		{
			if (!string.IsNullOrEmpty(GetContentTypePolicyXml(contentType)))
			{
				return true;
			}
		}
		return false;
	}

	internal static void MarkAsHavingPolicy(SPContentType ct)
	{
		if (HasPolicy(ct.ParentWeb) && HasPolicy(ct.ParentWeb.Site))
		{
			return;
		}
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite siteElev = new SPSite(ct.ParentWeb.Site.ID);
			MarkAsHavingPolicy(siteElev, null);
		});
	}

	internal static void MarkAsHavingPolicy(SPSite siteElev, SPWeb webElev)
	{
		if (siteElev == null)
		{
			throw new ArgumentNullException("siteElev");
		}
		if (!HasPolicy(siteElev))
		{
			siteElev.AllowUnsafeUpdates = true;
			SPWeb rootWeb = siteElev.RootWeb;
			rootWeb.AllowUnsafeUpdates = true;
			rootWeb.Properties["dlc_siteHasPolicy"] = bool.TrueString;
			rootWeb.Properties.Update();
		}
		if (webElev != null)
		{
			webElev.AllowUnsafeUpdates = true;
			webElev.Properties["dlc_webHasPolicy"] = bool.TrueString;
			webElev.Properties.Update();
		}
	}
}
