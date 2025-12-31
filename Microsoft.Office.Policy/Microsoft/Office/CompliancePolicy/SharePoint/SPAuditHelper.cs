using System;
using System.Collections.Generic;
using Microsoft.Office.Audit.Schema.SLAPI.SharePoint;
using Microsoft.Office.CompliancePolicy.PolicyConfiguration;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public static class SPAuditHelper
{
	private const int defRetentionNoView = 90;

	private const int defRetentionView = 30;

	private const bool defTrimAudit = true;

	public const string AuditPolicyAppliedPropetyKey = "dlc_auditpolicyapplied";

	private static SPAuditMaskType defAuditMask = SPAuditMaskType.None;

	private static readonly Dictionary<AuditableOperations, SPAuditMaskType> auditMaskMap = new Dictionary<AuditableOperations, SPAuditMaskType>
	{
		{
			AuditableOperations.None,
			SPAuditMaskType.None
		},
		{
			AuditableOperations.Administrate,
			SPAuditMaskType.None
		},
		{
			AuditableOperations.CreateUpdate,
			SPAuditMaskType.Update
		},
		{
			AuditableOperations.View,
			SPAuditMaskType.View
		},
		{
			AuditableOperations.MoveCopy,
			(SPAuditMaskType)6144
		},
		{
			AuditableOperations.Delete,
			(SPAuditMaskType)584
		},
		{
			AuditableOperations.Forward,
			SPAuditMaskType.None
		},
		{
			AuditableOperations.SendAsOthers,
			SPAuditMaskType.None
		},
		{
			AuditableOperations.PermissionChange,
			SPAuditMaskType.SecurityChange
		},
		{
			AuditableOperations.CheckOut,
			SPAuditMaskType.CheckOut
		},
		{
			AuditableOperations.CheckIn,
			SPAuditMaskType.CheckIn
		},
		{
			AuditableOperations.Workflow,
			SPAuditMaskType.Workflow
		},
		{
			AuditableOperations.Search,
			SPAuditMaskType.Search
		},
		{
			AuditableOperations.SchemaChange,
			SPAuditMaskType.SchemaChange
		},
		{
			AuditableOperations.ProfileChange,
			SPAuditMaskType.ProfileChange
		}
	};

	public static void UpdatePolicy(Dictionary<PolicyScenario, List<PolicyRuleConfig>> rules, SPSite spSite)
	{
		if (rules == null)
		{
			throw new ArgumentNullException("rules");
		}
		if (spSite == null)
		{
			throw new ArgumentNullException("spSite");
		}
		if (!rules.TryGetValue(PolicyScenario.AuditSettings, out var value))
		{
			removeAppliedPolicy(spSite);
			return;
		}
		if (value.Count > 1)
		{
			ULS.SendTraceTag(5903258u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Can't apply multiple audit policies to site collection \"{0}\"", spSite.OriginalUri.ToString());
			return;
		}
		if (value.Count == 0 || value[0] == null)
		{
			removeAppliedPolicy(spSite);
			return;
		}
		PolicyRuleConfig policyRuleConfig = value[0];
		PolicyRule policyRule = SPComplianceUtility.DeSerializePolicyRule(policyRuleConfig.RuleBlob);
		if (policyRule != null)
		{
			if (policyRule.Condition is AuditOperationsPredicate auditOperationsPredicate)
			{
				object parsedValue = auditOperationsPredicate.Value.ParsedValue;
				List<string> list = parsedValue as List<string>;
				if (list == null && parsedValue is string item)
				{
					List<string> list2 = new List<string>();
					list2.Add(item);
					list = list2;
				}
				SPAuditMaskType sPAuditMaskType = mapAuditMask(list);
				try
				{
					updateAuditSettings(spSite, sPAuditMaskType);
					setAuditPolicyAppliedFlag(spSite, newFlag: true);
					if (SPAuditLog.Enabled)
					{
						SharePointAuditRecord sharePointAuditRecord = new SharePointAuditRecord();
						sharePointAuditRecord.Operation = SharePointAuditOperation.AuditPolicyUpdate.ToString();
						if (spSite.RootWeb != null && spSite.RootWeb.CurrentUser != null)
						{
							sharePointAuditRecord.SetUserProperties(spSite.RootWeb.CurrentUser.LoginName);
						}
						sharePointAuditRecord.ItemType = ItemType.Site.ToString();
						sharePointAuditRecord.ObjectId = spSite.RootWeb.Url;
						SPAuditLog.WriteAudit(sharePointAuditRecord);
					}
					ULS.SendTraceTag(5903259u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Audit policy [{0}] applied to \"{1}\" Ok. AuditMask set to {2:X}", policyRuleConfig.Identity.ToString(), spSite.OriginalUri.ToString(), sPAuditMaskType);
					return;
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(5903260u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "UpdateAuditSettings for \"{0}\" failed with \"{1}\"", spSite.OriginalUri.ToString(), ex.Message);
					return;
				}
			}
			ULS.SendTraceTag(5903261u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "Malformed audit rule condition {0}", policyRuleConfig.RuleBlob);
		}
		else
		{
			ULS.SendTraceTag(5903262u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "Audit rule parse error {0}", policyRuleConfig.RuleBlob);
		}
	}

	public static bool FetchAuditPolicyAppliedFlag(SPSite spSite)
	{
		if (spSite == null)
		{
			throw new ArgumentNullException("spSite");
		}
		string text = spSite.RootWeb.AllProperties["dlc_auditpolicyapplied"] as string;
		if (!string.IsNullOrEmpty(text))
		{
			return string.Compare(text, bool.TrueString, StringComparison.OrdinalIgnoreCase) == 0;
		}
		return false;
	}

	private static void removePolicy(SPSite spSite)
	{
		try
		{
			updateAuditSettings(spSite, defAuditMask);
			setAuditPolicyAppliedFlag(spSite, newFlag: false);
			if (SPAuditLog.Enabled)
			{
				SharePointAuditRecord sharePointAuditRecord = new SharePointAuditRecord();
				sharePointAuditRecord.Operation = SharePointAuditOperation.AuditPolicyRemoved.ToString();
				if (spSite.RootWeb != null && spSite.RootWeb.CurrentUser != null)
				{
					sharePointAuditRecord.SetUserProperties(spSite.RootWeb.CurrentUser.LoginName);
				}
				sharePointAuditRecord.ItemType = ItemType.Site.ToString();
				sharePointAuditRecord.ObjectId = spSite.RootWeb.Url;
				SPAuditLog.WriteAudit(sharePointAuditRecord);
			}
			ULS.SendTraceTag(5903263u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "RemoveAuditPolicy for \"{0}\" Ok", spSite.OriginalUri.ToString());
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5903264u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "RemoveAuditPolicy for \"{0}\" failed with \"{1}\"", spSite.OriginalUri.ToString(), ex.Message);
		}
	}

	private static void removeAppliedPolicy(SPSite spSite)
	{
		if (FetchAuditPolicyAppliedFlag(spSite))
		{
			removePolicy(spSite);
		}
	}

	private static void updateAuditSettings(SPSite spSite, SPAuditMaskType newMask)
	{
		if (!spSite.TrimAuditLog)
		{
			spSite.TrimAuditLog = true;
		}
		int num = (((newMask & SPAuditMaskType.View) != SPAuditMaskType.None) ? 30 : 90);
		if (num != spSite.AuditLogTrimmingRetention)
		{
			spSite.AuditLogTrimmingRetention = num;
		}
		if (spSite.Audit.AuditFlags != newMask)
		{
			spSite.Audit.AuditFlags = newMask;
			spSite.Audit.Update();
		}
	}

	private static SPAuditMaskType mapAuditMask(List<string> rawAuditOperations)
	{
		SPAuditMaskType sPAuditMaskType = SPAuditMaskType.None;
		if (rawAuditOperations != null || rawAuditOperations.Count == 0)
		{
			foreach (string rawAuditOperation in rawAuditOperations)
			{
				if (Enum.TryParse<AuditableOperations>(rawAuditOperation, out var result))
				{
					SPAuditMaskType value = SPAuditMaskType.None;
					if (auditMaskMap.TryGetValue(result, out value))
					{
						sPAuditMaskType |= value;
						ULS.SendTraceTag(5903265u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Audit flag {0} added", value.ToString());
					}
					else
					{
						ULS.SendTraceTag(5903266u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "Unexpected auditable operation {0}", result.ToString());
					}
				}
				else
				{
					ULS.SendTraceTag(5903267u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "Unexpected auditable operation {0}", rawAuditOperation);
				}
			}
		}
		else
		{
			ULS.SendTraceTag(5903296u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "Audit policy provides empty list of audit operations.");
		}
		return sPAuditMaskType;
	}

	private static void setAuditPolicyAppliedFlag(SPSite spSite, bool newFlag)
	{
		if (newFlag != FetchAuditPolicyAppliedFlag(spSite))
		{
			spSite.RootWeb.AllProperties["dlc_auditpolicyapplied"] = newFlag.ToString();
			spSite.RootWeb.Update();
		}
	}
}
