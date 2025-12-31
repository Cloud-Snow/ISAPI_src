using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Xml;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.RecordsManagement.PolicyFeatures;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.RecordsManagement.InformationPolicy;

/// <summary>A policy item containing the custom settings for a single policy feature included in the information policy.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PolicyItem
{
	private const string attrUniqueIdKey = "UniqueId";

	private XmlNode m_xmlItem;

	private Policy m_container;

	/// <summary>Gets the ID of the policy feature that this policy item configures.</summary>
	/// <returns>A string that represents the ID of the policy feature that this policy item configures.</returns>
	public string Id => m_xmlItem.Attributes["featureId"].Value;

	/// <summary>Reserved for internal use.</summary>
	public bool BlockPreview
	{
		get
		{
			XmlAttribute xmlAttribute = m_xmlItem.Attributes["BlockPreview"];
			if (xmlAttribute == null)
			{
				return false;
			}
			return bool.Parse(xmlAttribute.Value);
		}
		set
		{
			XmlAttribute xmlAttribute = m_xmlItem.Attributes["BlockPreview"];
			if (xmlAttribute == null)
			{
				xmlAttribute = m_xmlItem.OwnerDocument.CreateAttribute("BlockPreview");
				m_xmlItem.Attributes.Append(xmlAttribute);
			}
			xmlAttribute.Value = (value ? Utility.AttributeTrueValue : Utility.AttributeFalseValue);
			m_container.Update();
		}
	}

	/// <summary>Gets the policy item name that is displayed in the Microsoft Office SharePoint Server 2007 interface.</summary>
	/// <returns>A string that represents the policy item name.</returns>
	public string Name
	{
		get
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlItem.OwnerDocument.NameTable);
			xmlNamespaceManager.AddNamespace("p", "office.server.policy");
			return m_xmlItem.SelectSingleNode("descendant::p:Name", xmlNamespaceManager).InnerText;
		}
	}

	/// <summary>Gets the long description of the policy item.</summary>
	/// <returns>A string that represents the long description of the policy item.</returns>
	public string Statement
	{
		get
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlItem.OwnerDocument.NameTable);
			xmlNamespaceManager.AddNamespace("p", "office.server.policy");
			XmlNode xmlNode = m_xmlItem.SelectSingleNode("descendant::p:Statement", xmlNamespaceManager);
			if (xmlNode == null)
			{
				return "";
			}
			return xmlNode.InnerText;
		}
	}

	/// <summary>Gets the concise description of the policy item. </summary>
	/// <returns>A string that represents the concise description of the policy item.</returns>
	public string Description
	{
		get
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlItem.OwnerDocument.NameTable);
			xmlNamespaceManager.AddNamespace("p", "office.server.policy");
			XmlNode xmlNode = m_xmlItem.SelectSingleNode("descendant::p:Description", xmlNamespaceManager);
			if (xmlNode == null)
			{
				return "";
			}
			return xmlNode.InnerText;
		}
	}

	/// <summary>Gets or sets any custom information the policy feature requires for operation.</summary>
	/// <returns>A string that represents any custom information the policy feature requires for operation.</returns>
	public string CustomData
	{
		get
		{
			XmlNode customDataNode = GetCustomDataNode(fEnsure: false);
			return ResetCustomDataNodeNamespace(customDataNode);
		}
		set
		{
			XmlNode customDataNode = GetCustomDataNode(fEnsure: true);
			customDataNode.InnerXml = (string.IsNullOrEmpty(value) ? string.Empty : value);
		}
	}

	internal string StaticId
	{
		get
		{
			string result = string.Empty;
			XmlAttribute xmlAttribute = m_xmlItem.Attributes["staticId"];
			if (xmlAttribute != null)
			{
				result = xmlAttribute.Value;
			}
			return result;
		}
	}

	internal PolicyItem(Policy parentPolicy, XmlNode xmlPolicyItem)
	{
		m_xmlItem = xmlPolicyItem;
		m_container = parentPolicy;
	}

	internal XmlNode GetCustomDataNode(bool fEnsure)
	{
		XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlItem.OwnerDocument.NameTable);
		xmlNamespaceManager.AddNamespace("p", "office.server.policy");
		XmlNode xmlNode = m_xmlItem.SelectSingleNode("descendant::p:CustomData", xmlNamespaceManager);
		if (xmlNode == null && fEnsure)
		{
			xmlNode = m_xmlItem.OwnerDocument.CreateNode(XmlNodeType.Element, "p", "CustomData", "office.server.policy");
			m_xmlItem.AppendChild(xmlNode);
		}
		return xmlNode;
	}

	private static string ResetCustomDataNodeNamespace(XmlNode node)
	{
		if (node == null)
		{
			return null;
		}
		string text = node.InnerXml;
		if (!string.IsNullOrEmpty(text))
		{
			text = text.Replace(" xmlns=\"office.server.policy\"", null);
		}
		return text;
	}

	/// <summary>Writes the changes made to the policy item back to the SharePoint content database.</summary>
	public void Update()
	{
		Update(DirtyItemOp.Change);
	}

	internal void Update(DirtyItemOp op)
	{
		UpdateGuid();
		if (m_container.m_ct != null)
		{
			PolicyFeature feature;
			IPolicyFeature policyFeatureImplementation = PolicyFeature.GetPolicyFeatureImplementation(Id, out feature);
			policyFeatureImplementation.OnCustomDataChange(this, m_container.m_ct);
		}
		m_container.Update();
		DirtyThisPolicy(op, skipOnConflict: false);
	}

	internal void DirtyThisPolicy(DirtyItemOp op, bool skipOnConflict)
	{
		PolicyDirtyItemCollection policyDirtyItemCollection = new PolicyDirtyItemCollection(m_container);
		policyDirtyItemCollection.Init(bCreateIfEmpty: true);
		DirtyPolicyItem(Id, policyDirtyItemCollection, op, skipOnConflict);
	}

	internal static void DirtyPolicyItem(string policyItemId, PolicyDirtyItemCollection dirtyCol, DirtyItemOp op, bool skipOnConflict)
	{
		if (skipOnConflict)
		{
			DirtyItemOp dirtyItemOp = dirtyCol[policyItemId];
			if (dirtyItemOp != DirtyItemOp.None && dirtyItemOp != op)
			{
				return;
			}
		}
		dirtyCol.AddItem(policyItemId, op);
		dirtyCol.Update();
	}

	internal void ProcessChanges(bool bOnDelete, int pmh, SPExecutionTimeCounter executionCounter)
	{
		PolicyFeature feature = null;
		IPolicyFeature policyFeature = null;
		try
		{
			policyFeature = PolicyFeature.GetPolicyFeatureImplementation(Id, out feature);
			if (m_container.m_ct != null && !Policy.InheritsPolicy(m_container.m_ct))
			{
				policyFeature.Register(m_container.m_ct);
			}
		}
		catch (Exception ex)
		{
			ULSEvent.eventDlcPolFeatureClassNA_ss.Send(Id, ex.ToString());
			return;
		}
		if (m_container.m_ct == null)
		{
			ProcessChangesForGlobalPolicy(bOnDelete);
			return;
		}
		if (m_container.m_ct.ParentList == null)
		{
			ProcessChangesForWebCT(bOnDelete);
			return;
		}
		uint num = ProcessChangesForListCT(policyFeature, bOnDelete, pmh, executionCounter);
		ULS.SendTraceTag(959870568u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Update Timer Job: {0} items were updated of content type {3} in list {1} on web {2}", num.ToString(NumberFormatInfo.InvariantInfo), m_container.m_ct.ParentList.Title, m_container.m_ct.ParentWeb.Url, m_container.m_ct.Name);
	}

	private void ProcessChangesForGlobalPolicy(bool bOnDelete)
	{
		if (m_container.m_ct != null)
		{
			return;
		}
		ContentIterator ci = new ContentIterator();
		ci.ProcessSite(m_container.Site, delegate(SPWeb web)
		{
			ULS.SendTraceTag(1633775669u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Processing global policy updates for policy feature {0} on web {1}.", Id, web.Url);
			foreach (SPContentType contentType in web.ContentTypes)
			{
				if (!Policy.InheritsPolicy(contentType))
				{
					Policy policy = Policy.GetPolicy(contentType, overwriteStaleSiteCollectionPolicy: false);
					if (policy != null && !policy.IsLocal && policy.Id == m_container.Id)
					{
						ULS.SendTraceTag(1633775670u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Pushing down global policy dirty state for policy feature {0} to content type {1} on web {2}.", Id, contentType.Name, web.Url);
						ProcessGlobalPolicyChange(policy, bOnDelete);
					}
				}
			}
			ci.ProcessLists(web.Lists, delegate(SPList list)
			{
				foreach (SPContentType contentType2 in list.ContentTypes)
				{
					if (!Policy.InheritsPolicy(contentType2))
					{
						Policy policy2 = Policy.GetPolicy(contentType2, overwriteStaleSiteCollectionPolicy: false);
						if (policy2 != null && !policy2.IsLocal && policy2.Id == m_container.Id)
						{
							ULS.SendTraceTag(1633775671u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Pushing down global policy dirty state for policy feature {0} to content type {1} on list {2} on web {3}.", Id, contentType2.Name, list.Title, web.Url);
							ProcessGlobalPolicyChange(policy2, bOnDelete);
						}
					}
				}
			}, delegate(SPList list, Exception e)
			{
				ULSEvent.eventDlcPolUpdProcessingFailedItemList_ssss.Send(web.Url, Id, list.Title, e.ToString());
				return false;
			});
		}, delegate(SPWeb web, Exception e)
		{
			ULSEvent.eventDlcPolUpdProcessingFailedItem_sss.Send(web.Url, Id, e.ToString());
			return false;
		});
	}

	private void ProcessChangesForWebCT(bool bOnDelete)
	{
		if (m_container.m_ct != null && m_container.m_ct.ParentList == null)
		{
			PushDownPolicyChanges(m_container.m_ct, Id, bOnDelete);
		}
	}

	internal static void PushDownPolicyChanges(SPContentType parentCT, string policyItemId, bool bOnDelete)
	{
		if (parentCT == null)
		{
			throw new ArgumentNullException("parentCT");
		}
		IList<SPContentTypeUsage> usages = SPContentTypeUsage.GetUsages(parentCT);
		SortedList<string, List<SPContentTypeUsage>> sortedList = new SortedList<string, List<SPContentTypeUsage>>(usages.Count);
		List<SPContentTypeUsage> list = null;
		foreach (SPContentTypeUsage item in usages)
		{
			if (item.IsUrlToList)
			{
				if (!sortedList.ContainsKey(item.Url))
				{
					list = new List<SPContentTypeUsage>(usages.Count);
					list.Add(item);
					sortedList.Add(item.Url, list);
				}
				else
				{
					list = sortedList[item.Url];
					list.Add(item);
				}
			}
		}
		SPWeb sPWeb = null;
		string serverRelativeUrl = parentCT.ParentWeb.ServerRelativeUrl;
		bool flag = false;
		bool flag2 = false;
		foreach (string key in sortedList.Keys)
		{
			list = sortedList[key];
			try
			{
				flag2 = false;
				string text = CommonUtilities.EnsureUrlStartsWithSlash(key.Substring(0, key.LastIndexOf('/')));
				if (sPWeb == null || string.Compare(sPWeb.ServerRelativeUrl, text, StringComparison.OrdinalIgnoreCase) != 0)
				{
					if (sPWeb != null && !flag)
					{
						sPWeb.Close();
					}
					flag = string.Compare(serverRelativeUrl, text, StringComparison.OrdinalIgnoreCase) == 0;
					sPWeb = (flag ? parentCT.ParentWeb : parentCT.ParentWeb.Site.OpenWeb(key, requireExactUrl: false));
					if (sPWeb == null)
					{
						ULS.SendTraceTag(1630828650u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Update Timer Job: There is no web called {0}. Skipping usage list {1} for content type {2}", text, key, parentCT.Name);
					}
				}
				SPWeb parentWeb = parentCT.ParentWeb;
				SPList sPList = null;
				try
				{
					sPList = sPWeb.GetList(key);
				}
				catch (ArgumentException)
				{
					ULS.SendTraceTag(1630828651u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Update Timer Job: There is no list called {0} in site {1}. Skipping usage list {0} for content type {2}", key, text, parentCT.Name);
					throw;
				}
				foreach (SPContentTypeUsage item2 in list)
				{
					SPContentType sPContentType = sPList.ContentTypes[item2.Id];
					Policy policy = Policy.GetPolicy(sPContentType, overwriteStaleSiteCollectionPolicy: false);
					if (policy != null)
					{
						ULS.SendTraceTag(1633775672u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Pushing down policy dirty state for policy feature {0} from web content type {1} to list {2} on web {3}.", policyItemId, sPContentType.Name, sPList.Title, parentWeb.Url);
						PolicyItem policyItem = policy.Items[policyItemId];
						if (policyItem != null)
						{
							policyItem.DirtyThisPolicy(bOnDelete ? DirtyItemOp.Delete : DirtyItemOp.Change, bOnDelete);
						}
						else if (bOnDelete)
						{
							PolicyDirtyItemCollection policyDirtyItemCollection = new PolicyDirtyItemCollection(policy);
							policyDirtyItemCollection.Init(bCreateIfEmpty: true);
							DirtyPolicyItem(policyItemId, policyDirtyItemCollection, DirtyItemOp.Delete, skipOnConflict: true);
						}
					}
				}
				flag2 = true;
			}
			finally
			{
				if (!flag2)
				{
					ULS.SendTraceTag(1630828652u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Update Timer Job: Usage list {0} could not be updated for changes in content type {1}", key, parentCT.Name);
					if (sPWeb != null && !flag)
					{
						sPWeb.Close();
						sPWeb = null;
					}
				}
			}
		}
	}

	private uint ProcessChangesForListCT(IPolicyFeature policyFeature, bool bOnDelete, int pmh, SPExecutionTimeCounter executionCounter)
	{
		SPContentType ct = m_container.m_ct;
		SPWeb parentWeb = ct.ParentWeb;
		SPList parentList = ct.ParentList;
		if (Id == Expiration.PolicyId)
		{
			ListPolicySettings listPolicySettings = new ListPolicySettings(parentList);
			if (ListPolicySettings.IsListPolicyFeatureEnabled(m_container.Site) && listPolicySettings.UseListPolicy)
			{
				ULS.SendTraceTag(1633775673u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Skipping processing for dirty retention policy on content type {0} because the list {1} on web {2} is deferring to location.", ct.Name, parentList.Title, parentWeb.Url);
				return 0u;
			}
		}
		ULS.SendTraceTag(1633775920u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Processing update for policy feature {0} from list content type {1} on list {2} on web {3}.", Id, ct.Name, parentList.Title, parentWeb.Url);
		ContentIterator.EnsureContentTypeIndexed(parentList);
		string strQuery = ContentIterator.ItemsOfContentTypeQuery(ct.Name);
		uint totalItemCount = 0u;
		bool bSuccess = true;
		ContentIterator ci = new ContentIterator();
		ci.ProcessListItems(parentList, strQuery, fRecursive: true, delegate(SPListItemCollection items)
		{
			ci.ProcessItems(items, fIncludeFolderItems: true, delegate(SPListItem listItem)
			{
				ULS.SendTraceTag(1633775921u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Processing update for policy feature {0} for item {1}.", Id, listItem.Url);
				if (bOnDelete)
				{
					bSuccess = policyFeature.ProcessListItemOnRemove(m_container.Site, listItem);
				}
				else
				{
					bSuccess = policyFeature.ProcessListItem(m_container.Site, this, listItem);
				}
				if (!bSuccess)
				{
					ULS.SendTraceTag(1718235445u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "PolicyItem CI cancelled when processing update for policy feature {0} for item {1} because policy feature process failed.", Id, listItem.Url);
					ci.Cancel = true;
				}
				else
				{
					ULS.PerfmonInstanceIncrement(pmh, PCID.DlcRecordsProcessed_Total, 1L);
					if (executionCounter != null)
					{
						ULS.PerfmonInstanceIncrement(pmh, PCID.DlcRecordsProcessed_RawFraction, 1L);
						ULS.PerfmonInstanceSet(pmh, PCID.DlcRecordsProcessed_RawFractionBase, (long)(executionCounter.ElapsedTime.TotalSeconds * 100.0));
					}
					totalItemCount++;
				}
			}, null);
		}, null);
		return totalItemCount;
	}

	private void ProcessGlobalPolicyChange(Policy localPolicy, bool bDeleted)
	{
		if (localPolicy != null)
		{
			PolicyItem policyItem = localPolicy.Items[Id];
			if (policyItem == null)
			{
				localPolicy.Items.Add(Id, CustomData);
			}
			else if (bDeleted)
			{
				localPolicy.Items.Delete(Id);
			}
			else if (policyItem.CustomData != CustomData)
			{
				policyItem.CustomData = CustomData;
				policyItem.Update();
			}
		}
	}

	private void UpdateGuid()
	{
		string value = Guid.NewGuid().ToString();
		XmlAttribute xmlAttribute = m_xmlItem.Attributes["UniqueId"];
		if (xmlAttribute == null)
		{
			xmlAttribute = m_xmlItem.OwnerDocument.CreateAttribute("UniqueId");
			m_xmlItem.Attributes.Append(xmlAttribute);
		}
		xmlAttribute.Value = value;
	}
}
