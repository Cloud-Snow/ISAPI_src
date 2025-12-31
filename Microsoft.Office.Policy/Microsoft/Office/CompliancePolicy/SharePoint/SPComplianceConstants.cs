using System;
using System.Collections.Generic;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public static class SPComplianceConstants
{
	public const string SearchBoolValueTrue = "true";

	public const string SearchBoolValueFalse = "false";

	public const char MultiValueSearchValueDelimiter = ';';

	public const string PolicyTagsPropertyName = "PolicyTags";

	public const int SearchPageSize = 200;

	public const string SPWorkloadIdentifier = "SharePoint";

	public const int BulkOperationBatchSize = 100;

	public const int ScopeCleanUpInterval = 30;

	public const int TimeUsageWeight = 3;

	public const int RunningTaskUsageWeight = 2;

	public const string ListPolicyDefinitionIdProperty = "ip_listPolicyDefinitionId";

	public const string ListPolicyRuleIdProperty = "ip_listRetentionRuleId";

	public const string SiteLastScopeCleanUpProperty = "ip_LastScopeScleanUp";

	public const string ListHasCompliancePolicyFields = "ip_listHasCompliancePolicyFields";

	public const string TenantInfo = "UnifiedPolicySyncTenantInfo";

	public const string TenantInfoOfOD4B = "UnifiedPolicySyncTenantInfoOfOD4B";

	public const string EOPAppPrincipalId = "00000007-0000-0ff1-ce00-000000000000";

	public const string ContentAppPermissionProviderTypeId = "f81d8446-53a4-4752-a2d4-834f87a2e267";

	public const int SiteCollectionBindingDepth = 2147483644;

	public const int SiteCollectionTemplateBindingDepth = 2147483645;

	public static readonly Guid DarTaskInfoWorkItemType = new Guid("29A8C505-1DAA-44E9-8974-B7BA3996794B");

	public static readonly List<string> ExcludedSiteTemplates = new List<string> { "POLICYCTR", "EDISC", "TBH", "TENANTADMIN", "OFFILE", "OFFILE", "CENTRALADMIN", "MYSITE", "SPSMSITEHOST" };

	public static readonly string CompliancePolicyCenterTemplate = "POLICYCTR#0";

	public static readonly string LastPolicyProcessTimeTag = "ip_lastCompliancePolicyProcessTime";

	public static readonly string TenantPolicyConfigProperty = "ip_tenantPolicyConfig";
}
