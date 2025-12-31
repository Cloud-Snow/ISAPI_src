using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.Office.CompliancePolicy.PolicyConfiguration;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;
using Microsoft.Office.CompliancePolicy.SharePoint;
using Microsoft.Office.CompliancePolicy.SharePoint.Dar;
using Microsoft.Office.DocumentManagement;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Discovery;

internal class SiteRetentionFeatureReceiver : SPFeatureReceiver
{
	private SPLog log;

	private SPLog Log
	{
		get
		{
			if (log == null)
			{
				log = SPLog.GetInstance(GetType());
			}
			return log;
		}
	}

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		if (properties == null || properties.Feature == null || !(properties.Feature.Parent is SPSite sPSite))
		{
			return;
		}
		Uri uri = new Uri(sPSite.Url);
		string policyCenterUrl = SPComplianceUtility.GetPolicyCenterUrl(sPSite.RootWeb);
		if (policyCenterUrl != null)
		{
			Uri uri2 = null;
			try
			{
				uri2 = new Uri(policyCenterUrl);
			}
			catch (UriFormatException ex)
			{
				ULS.SendTraceTag(9205019u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "Policy center with ill formatted url {0} will be replaced by {1}. Exception: {2}", policyCenterUrl, sPSite.Url, ex.ToString());
			}
			if (uri2 != null)
			{
				if (uri2 != uri)
				{
					if (SPSite.Exists(uri2))
					{
						ULS.SendTraceTag(4485188u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Error creating policy center. It already exists at: {0}", policyCenterUrl);
						throw new SPException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_PolicyCenterAlreadyExists, policyCenterUrl));
					}
					ULS.SendTraceTag(9205020u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "Non existed Policy center url at: {0} will be overwrote by {1}.", policyCenterUrl, sPSite.Url);
				}
				else
				{
					ULS.SendTraceTag(9205021u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "Policy center with same url already exists at: {0}", policyCenterUrl);
				}
			}
		}
		ULS.SendTraceTag(4485189u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Creating policy center at: {0}", policyCenterUrl);
		try
		{
			SPComplianceUtility.SetPolicyCenterUrl(sPSite, uri);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(4334032u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Error creating policy center url during SiteLevelPolicy feature activation: {0}", ex2.ToString());
			throw new SPException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_UrlSetError));
		}
		Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(sPSite.EventReceivers, typeof(SiteLevelPolicySiteEventReceiver).Name, typeof(SiteLevelPolicySiteEventReceiver), SPEventReceiverType.SiteDeleting, 65535, SPEventReceiverSynchronization.Synchronous);
		using (SPPolicyStore sPPolicyStore = new SPPolicyStore(sPSite.RootWeb))
		{
			Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(sPPolicyStore.PolicyDefinitionsList.EventReceivers, typeof(SiteLevelPolicyItemEventReceiver).Name, typeof(SiteLevelPolicyItemEventReceiver), SPEventReceiverType.ItemDeleting, 4000, SPEventReceiverSynchronization.Synchronous);
			try
			{
				CreateSampleItems(sPPolicyStore, sPSite);
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(4543758u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Error creating sample items for policy center: {0}", ex3.ToString());
			}
		}
		using (SPDarTaskStore sPDarTaskStore = new SPDarTaskStore(sPSite.RootWeb))
		{
			try
			{
				sPDarTaskStore.InitializeDarTaskAggregate();
			}
			catch (Exception ex4)
			{
				ULS.SendTraceTag(4806428u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Error creating Dar Task Aggregate items for policy center: {0}", ex4.ToString());
			}
		}
		ResetNavBars(sPSite);
		RegisterItemDeletingEventReceivers(sPSite);
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		if (properties == null || properties.Feature == null || properties.Feature.Parent == null || upgradeActionName == null)
		{
			return;
		}
		if (!(properties.Feature.Parent is SPSite sPSite))
		{
			Log.ErrorTag(9315529u, upgradeActionName + ": Feature parent site is null");
			return;
		}
		if (sPSite.RootWeb == null)
		{
			Log.ErrorTag(9315530u, upgradeActionName + ": Feature parent site RootWeb is null.");
			return;
		}
		switch (upgradeActionName)
		{
		case "UpgradeNavBars":
			ResetNavBars(sPSite);
			break;
		case "DeleteOldPages":
		{
			SPWeb rootWeb = sPSite.RootWeb;
			Log.InfoTag(9315531u, "Running DeleteOldPages upgrade action: deleting file.");
			string[] array = ParseParameterIntoArray(parameters["FilesToDelete"]);
			string[] array2 = array;
			foreach (string strUrl in array2)
			{
				SPFile file = rootWeb.GetFile(strUrl);
				if (file != null && file.Exists)
				{
					file.Delete();
					Log.InfoTag(9315532u, "File deleted: {0}", file.Url);
				}
			}
			Log.InfoTag(9315533u, "Finished running DeleteOldPages upgrade action: deleting file.");
			break;
		}
		case "RegisterEventReceivers":
			RegisterItemDeletingEventReceivers(sPSite);
			break;
		}
	}

	internal void RegisterItemDeletingEventReceivers(SPSite site)
	{
		if (!SPGlobal.IsSPO)
		{
			using (SPPolicyStore sPPolicyStore = new SPPolicyStore(site.RootWeb))
			{
				RegisterItemDeletingEventReceiver(sPPolicyStore.PolicyDefinitionsList.EventReceivers, typeof(PolicyDefinitionListEventReceiver));
				RegisterItemDeletingEventReceiver(sPPolicyStore.PolicyBindingsList.EventReceivers, typeof(PolicyBindingListEventReceiver));
			}
		}
	}

	internal void RegisterItemDeletingEventReceiver(SPEventReceiverDefinitionCollection eventReceivers, Type receiverType)
	{
		bool flag = false;
		foreach (SPEventReceiverDefinition eventReceiver in eventReceivers)
		{
			if (eventReceiver.Class == receiverType.FullName)
			{
				flag = true;
				Log.InfoTag(17429275u, receiverType.Name + " already exists.");
				break;
			}
		}
		if (!flag)
		{
			Log.InfoTag(17429276u, "Adding " + receiverType.Name);
			Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(eventReceivers, receiverType.Name, receiverType, SPEventReceiverType.ItemDeleting, 10000);
		}
	}

	private static void CreateSampleItems(SPPolicyStore store, SPSite site)
	{
		Guid policyId = CreateSampleDefinition(store, Microsoft.SharePoint.Utilities.SPUtility.GetLocalizedString("$Resources:dlccore,PolicyDefinitionListInstance_SampleItem1Name;", null, site.RootWeb.Language), Microsoft.SharePoint.Utilities.SPUtility.GetLocalizedString("$Resources:dlccore,PolicyDefinitionListInstance_SampleItem1Description;", null, site.RootWeb.Language));
		CreatePolicyRule(store, policyId, Microsoft.SharePoint.Utilities.SPUtility.GetLocalizedString("$Resources:dlccore,PolicyRuleListInstance_SampleItem1Name;", null, site.RootWeb.Language), 5, isDefault: true);
		CreatePolicyRule(store, policyId, Microsoft.SharePoint.Utilities.SPUtility.GetLocalizedString("$Resources:dlccore,PolicyRuleListInstance_SampleItem2Name;", null, site.RootWeb.Language), 3, isDefault: false);
		CreatePolicyRule(store, policyId, Microsoft.SharePoint.Utilities.SPUtility.GetLocalizedString("$Resources:dlccore,PolicyRuleListInstance_SampleItem3Name;", null, site.RootWeb.Language), 1, isDefault: false);
		Guid policyId2 = CreateSampleDefinition(store, Microsoft.SharePoint.Utilities.SPUtility.GetLocalizedString("$Resources:dlccore,PolicyDefinitionListInstance_SampleItem2Name;", null, site.RootWeb.Language), Microsoft.SharePoint.Utilities.SPUtility.GetLocalizedString("$Resources:dlccore,PolicyDefinitionListInstance_SampleItem2Description;", null, site.RootWeb.Language));
		CreatePolicyRule(store, policyId2, Microsoft.SharePoint.Utilities.SPUtility.GetLocalizedString("$Resources:dlccore,PolicyRuleListInstance_SampleItem4Name;", null, site.RootWeb.Language), 5, isDefault: true);
	}

	private static void CreatePolicyRule(SPPolicyStore store, Guid policyId, string name, int years, bool isDefault)
	{
		PolicyRule policyRule = new PolicyRule();
		policyRule.Name = name;
		policyRule.Actions = new List<Microsoft.Office.CompliancePolicy.PolicyEvaluation.Action>
		{
			new SPRecycleAction()
		};
		policyRule.Condition = new QueryPredicate(new GreaterThanPredicate(new Property("Item.ModifiedAgeInYears", typeof(int)), new List<string> { years.ToString(CultureInfo.InvariantCulture) }));
		PolicyRule policyRule2 = policyRule;
		SPPolicyRule sPPolicyRule = SPPolicyStore.CreatePolicyRule();
		sPPolicyRule.Rule = policyRule2;
		sPPolicyRule.Name = policyRule2.Name;
		sPPolicyRule.PolicyDefinitionConfigId = policyId;
		sPPolicyRule.Scenario = PolicyScenario.Retention;
		sPPolicyRule.Source = PolicySource.Local;
		sPPolicyRule.Workload = Workload.SharePoint;
		store.UpdatePolicyRule(sPPolicyRule);
		if (isDefault)
		{
			SPPolicyDefinition sPPolicyDefinition = (SPPolicyDefinition)store.GetPolicyDefinition(policyId);
			sPPolicyDefinition.DefaultPolicyRuleConfigId = sPPolicyRule.Identity;
			store.UpdatePolicyDefinition(sPPolicyDefinition);
		}
	}

	private static Guid CreateSampleDefinition(SPPolicyStore store, string name, string description)
	{
		SPPolicyDefinition sPPolicyDefinition = SPPolicyStore.CreatePolicyDefinition();
		sPPolicyDefinition.Identity = Guid.NewGuid();
		sPPolicyDefinition.WhenCreatedUTC = DateTime.UtcNow;
		sPPolicyDefinition.WhenChangedUTC = DateTime.UtcNow;
		sPPolicyDefinition.Mode = Microsoft.Office.CompliancePolicy.PolicyConfiguration.Mode.Enforce;
		sPPolicyDefinition.Name = name;
		sPPolicyDefinition.Source = PolicySource.Local;
		sPPolicyDefinition.Description = description;
		store.UpdatePolicyDefinition(sPPolicyDefinition);
		return sPPolicyDefinition.Identity;
	}

	private void ResetNavBars(SPSite site)
	{
		if (site == null || site.Url == null)
		{
			string output = ((site != null) ? "site url is null." : "site is null.");
			Log.ErrorTag(9315534u, output);
			return;
		}
		Log.InfoTag(9315535u, "Start upgrading the Compliance Policy Center site collection with url: {0}", site.Url);
		SPNavigationNodeCollection quickLaunch = site.RootWeb.Navigation.QuickLaunch;
		Log.InfoTag(9315536u, "Start deleting old quick launch nodes.");
		DeleteQuickLaunchNodes(quickLaunch);
		uint lCID = (uint)site.RootWeb.UICulture.LCID;
		string serverRelativeUrl = site.RootWeb.ServerRelativeUrl;
		SPNavigationNode[] array = new SPNavigationNode[7];
		Log.InfoTag(9315537u, "Constructing new nodes.");
		array[0] = CreateNavNode("CompliancePolicyNavDeletionHome", "DeletionPolicies.aspx", lCID, serverRelativeUrl);
		array[1] = CreateNavNode("CompliancePolicyNavDLPHome", "DLPPolicies.aspx", lCID, serverRelativeUrl);
		array[2] = CreateNavNode("RetentionPolicyNavPoliciesHome", "DefinitionsModule.aspx", lCID, serverRelativeUrl);
		array[3] = CreateNavNode("RetentionPolicyNavTemplateAssignmentHome", "TemplateAssociations.aspx?FilterField1=PolicyAssociationType&FilterValue1=SPTemplate", lCID, serverRelativeUrl);
		array[4] = CreateNavNode("RetentionPolicyNavSiteAssignmentHome", "SiteAssociations.aspx?FilterField1=PolicyAssociationType&FilterValue1=SPSiteCollection", lCID, serverRelativeUrl);
		array[5] = CreateNavNode("CompliancePolicyNavDLPManagement", "DLPManagement.aspx", lCID, serverRelativeUrl);
		array[6] = CreateNavNode("CompliancePolicyNavDLPAssignments", "DLPBindings.aspx", lCID, serverRelativeUrl);
		Log.InfoTag(9315538u, "Adding top level nodes.");
		quickLaunch.AddAsFirst(array[0]);
		quickLaunch.AddAsLast(array[1]);
		Log.InfoTag(9315539u, "Adding child nodes.");
		array[0].Children.AddAsFirst(array[2]);
		array[0].Children.Add(array[3], array[2]);
		array[0].Children.AddAsLast(array[4]);
		array[1].Children.AddAsFirst(array[5]);
		array[1].Children.AddAsLast(array[6]);
		Log.InfoTag(9315540u, "Refreshing node status.");
		SPNavigationNode[] array2 = array;
		foreach (SPNavigationNode sPNavigationNode in array2)
		{
			sPNavigationNode.Update();
		}
		Log.InfoTag(9315541u, "Finished upgrading the Compliance Policy Center site collection with url: {0}", site.Url);
	}

	private SPNavigationNode CreateNavNode(string resName, string pageurl, uint lcid, string relativeUrl)
	{
		string localizedString = Microsoft.SharePoint.Utilities.SPUtility.GetLocalizedString("$Resources:dlccore," + resName + ";", null, lcid);
		string url = SPUrlUtility.CombineUrl(relativeUrl, HttpEncodingUtility.UrlPathEncode(pageurl));
		return new SPNavigationNode(localizedString, url);
	}

	private void DeleteQuickLaunchNodes(SPNavigationNodeCollection allNodes)
	{
		List<SPNavigationNode> list = new List<SPNavigationNode>();
		foreach (SPNavigationNode allNode in allNodes)
		{
			list.Add(allNode);
		}
		list.ForEach(delegate(SPNavigationNode node)
		{
			if (node.Children != null && node.Children.Count != 0)
			{
				Log.InfoTag(9315542u, "Deleting child nodes of node \"{0}\" with url: {1}", node.Title, node.Url);
				DeleteQuickLaunchNodes(node.Children);
			}
			Log.InfoTag(9315543u, "Deleting node \"{0}\" with url: {1}", node.Title, node.Url);
			allNodes.Delete(node);
		});
	}

	private string[] ParseParameterIntoArray(string parameter)
	{
		string[] array = null;
		if (!string.IsNullOrEmpty(parameter))
		{
			array = parameter.Trim().Split('|');
			for (int i = 0; i < array.Length; i++)
			{
				array[i] = array[i].Trim();
			}
		}
		return array;
	}
}
