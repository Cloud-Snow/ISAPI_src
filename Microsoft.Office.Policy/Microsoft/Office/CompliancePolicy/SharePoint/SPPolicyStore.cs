using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using Microsoft.Office.CompliancePolicy.ComplianceData;
using Microsoft.Office.CompliancePolicy.Dar;
using Microsoft.Office.CompliancePolicy.PolicyConfiguration;
using Microsoft.Office.CompliancePolicy.PolicySync;
using Microsoft.Office.CompliancePolicy.SharePoint.Dar;
using Microsoft.Office.CompliancePolicy.SharePoint.Internal;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.DocumentManagement.Server;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.AppManagement;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public class SPPolicyStore : PolicyConfigProvider
{
	private SPSite policyStoreSite;

	private SPWeb policyStoreWeb;

	private bool shouldDisposeSite;

	private PolicyStoreContext policyStoreContext;

	internal SPWeb PolicyStoreWeb => policyStoreWeb;

	internal SPList PolicyDefinitionsList => EcmCommonUrls.GetList(policyStoreWeb, EcmCommonUrls.Id.PolicyDefinitionList);

	internal SPList PolicyBindingsList => EcmCommonUrls.GetList(policyStoreWeb, EcmCommonUrls.Id.PolicyBindingList);

	internal SPList PolicyAssociationsList => EcmCommonUrls.GetList(policyStoreWeb, EcmCommonUrls.Id.PolicyAssociationList);

	internal SPList PolicyRulesList => EcmCommonUrls.GetList(policyStoreWeb, EcmCommonUrls.Id.PolicyRuleList);

	public Uri ComplianceUrl
	{
		get
		{
			string text = policyStoreWeb.AllProperties[SPComplianceConstants.TenantPolicyConfigProperty] as string;
			if (string.IsNullOrWhiteSpace(text))
			{
				return null;
			}
			TenantPolicyConfig tenantPolicyConfig = new TenantPolicyConfig(text);
			if (!string.IsNullOrWhiteSpace(tenantPolicyConfig.ComplianceUrl))
			{
				return new Uri(tenantPolicyConfig.ComplianceUrl, UriKind.Absolute);
			}
			return null;
		}
	}

	public SPPolicyStore(SPWeb web)
		: this(web, new SPExecutionLog())
	{
	}

	internal SPPolicyStore(string policyStoreUrl)
		: this(policyStoreUrl, new SPExecutionLog(), PolicyStoreContext.None)
	{
	}

	internal SPPolicyStore(SPWeb web, ExecutionLog logProvider)
		: base(logProvider)
	{
		if (web == null)
		{
			throw new SPPermanentPolicyException("web cannot be null");
		}
		CheckSiteLevelPolicyFeatureEnabled(web.Site);
		policyStoreWeb = web;
	}

	internal SPPolicyStore(string policyStoreUrl, ExecutionLog logProvider, PolicyStoreContext policyStoreContext)
		: base(logProvider)
	{
		if (string.IsNullOrEmpty(policyStoreUrl))
		{
			throw new SPPermanentPolicyException("policyStoreUrl cannot be null");
		}
		policyStoreSite = new SPSite(policyStoreUrl);
		shouldDisposeSite = true;
		CheckSiteLevelPolicyFeatureEnabled(policyStoreSite);
		policyStoreWeb = policyStoreSite.RootWeb;
		this.policyStoreContext = policyStoreContext;
	}

	protected override void Dispose(bool disposing)
	{
		if (shouldDisposeSite)
		{
			policyStoreSite.Dispose();
		}
		base.Dispose(disposing);
	}

	private static void CheckSiteLevelPolicyFeatureEnabled(SPSite site)
	{
		if (!SPComplianceUtility.IsSiteLevelPolicyFeatureEnabled(site))
		{
			throw new SPPermanentPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_FeatureNotActivated));
		}
	}

	private static Guid? GetNullableGuidByLookupId(object lookupIdObject, SPList list, string fieldName)
	{
		if (!(lookupIdObject is string fieldValue))
		{
			return null;
		}
		SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue(fieldValue);
		if (string.IsNullOrEmpty(sPFieldLookupValue.LookupValue))
		{
			return null;
		}
		SPListItem itemByIdSelectedFields = list.GetItemByIdSelectedFields(sPFieldLookupValue.LookupId, fieldName);
		if (!(itemByIdSelectedFields[fieldName] is string input))
		{
			return null;
		}
		return Guid.Parse(input);
	}

	private static Guid GetGuidByLookupId(object lookupIdObject, SPList list, string fieldName)
	{
		if (!(lookupIdObject is string fieldValue))
		{
			throw new SPPerObjectPolicyException("lookupIdObject is not a lookup string");
		}
		return GetGuidByLookupId(new SPFieldLookupValue(fieldValue), list, fieldName);
	}

	private static Guid GetGuidByLookupId(SPFieldLookupValue lookupValue, SPList list, string fieldName)
	{
		if (lookupValue == null)
		{
			throw new SPPerObjectPolicyException("lookupValue");
		}
		if (string.IsNullOrEmpty(lookupValue.LookupValue))
		{
			throw new SPPerObjectPolicyException("lookup object does not exists");
		}
		SPListItem itemByIdSelectedFields = list.GetItemByIdSelectedFields(lookupValue.LookupId, fieldName);
		string input = itemByIdSelectedFields[fieldName] as string;
		return Guid.Parse(input);
	}

	private static SPFieldLookupValue GetLookupIdByGuid(Guid? nullable, SPList list, Guid guidFieldId)
	{
		if (nullable.GetValueOrDefault() == Guid.Empty)
		{
			return null;
		}
		SPListItem listItem = GetListItem(list, guidFieldId, nullable.Value.ToString());
		if (listItem != null)
		{
			return new SPFieldLookupValue(listItem.ID, "");
		}
		return null;
	}

	private static SPListItem GetListItem(SPList list, Guid fieldId, string value)
	{
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = string.Format(CultureInfo.InvariantCulture, "\r\n<Where>\r\n <Eq>\r\n  <FieldRef ID='{0}'/>\r\n  <Value Type='Text'>{1}</Value>\r\n </Eq>\r\n</Where>", new object[2]
		{
			fieldId.ToString(),
			value
		});
		sPQuery.RowLimit = 1u;
		SPListItemCollection items = list.GetItems(sPQuery);
		if (items != null && items.Count == 1)
		{
			return items[0];
		}
		return null;
	}

	private static SPListItemCollection GetListItems(SPList list, Guid fieldId, string value)
	{
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = string.Format(CultureInfo.InvariantCulture, "\r\n<Where>\r\n <Eq>\r\n  <FieldRef ID='{0}'/>\r\n  <Value Type='Text'>{1}</Value>\r\n </Eq>\r\n</Where>", new object[2]
		{
			fieldId.ToString(),
			value
		});
		SPListItemCollection items = list.GetItems(sPQuery);
		if (items != null && items.Count > 0)
		{
			return items;
		}
		return null;
	}

	private static SPListItemCollection GetListItems(SPList list, Guid fieldId1, string value1, Guid fieldId2, string value2)
	{
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = string.Format(CultureInfo.InvariantCulture, "\r\n<Where>\r\n <And>\r\n   <Eq>\r\n     <FieldRef ID='{0}'/>\r\n     <Value Type='Text'>{1}</Value>\r\n   </Eq>\r\n   <Eq>\r\n     <FieldRef ID='{2}'/>\r\n     <Value Type='Text'>{3}</Value>\r\n   </Eq>\r\n </And>\r\n</Where>", fieldId1.ToString(), value1, fieldId2.ToString(), value2);
		SPListItemCollection items = list.GetItems(sPQuery);
		if (items != null && items.Count > 0)
		{
			return items;
		}
		return null;
	}

	private static SPListItemCollection GetLookupListItems(SPList list, Guid lookupFieldId, int idValue)
	{
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = string.Format(CultureInfo.InvariantCulture, "\r\n<Where>\r\n <Eq>\r\n  <FieldRef ID='{0}' LookupId='TRUE' />\r\n  <Value Type='Lookup'>{1}</Value>\r\n </Eq>\r\n</Where>", new object[2]
		{
			lookupFieldId.ToString(),
			idValue
		});
		SPListItemCollection items = list.GetItems(sPQuery);
		if (items != null && items.Count > 0)
		{
			return items;
		}
		return null;
	}

	private static void DoBulkOperation(SPList list, string queryString, string additionViewFields, Func<BatchXmlWriter, SPListItem, bool> xmlWriterHanlder)
	{
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = queryString;
		sPQuery.ViewFields = ContentIterator.ItemCoreViewFields + additionViewFields;
		sPQuery.ViewFieldsOnly = true;
		sPQuery.RowLimit = 200u;
		ContentIterator ci = new ContentIterator();
		BatchXmlWriter batchWriter = null;
		try
		{
			int itemCount = 0;
			ci.ProcessListItems(list, sPQuery, delegate(SPListItemCollection items)
			{
				ci.ProcessItems(items, delegate(SPListItem item)
				{
					if (batchWriter == null)
					{
						batchWriter = new BatchXmlWriter();
						batchWriter.StartBatch();
					}
					if (xmlWriterHanlder(batchWriter, item))
					{
						itemCount++;
					}
					if (itemCount == 100)
					{
						batchWriter.EndBatch();
						list.ParentWeb.ProcessBatchData(batchWriter.ToString());
						batchWriter.Dispose();
						batchWriter = null;
						itemCount = 0;
					}
				}, delegate(SPListItem item, Exception e)
				{
					ULS.SendTraceTag(4297104u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "SiteLevelPolicy: Bulk operation failed with Exception {0}: {1}", e.Message, e.StackTrace);
					return false;
				});
			}, delegate(SPListItemCollection items, Exception e)
			{
				ULS.SendTraceTag(4297105u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "SiteLevelPolicy: Bulk operation failed with Exception {0}: {1}", e.Message, e.StackTrace);
				return false;
			});
			if (batchWriter != null)
			{
				batchWriter.EndBatch();
				list.ParentWeb.ProcessBatchData(batchWriter.ToString());
				batchWriter.Dispose();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4297106u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "SiteLevelPolicy: Bulk operation failed with Exception {0}: {1}", ex.Message, ex.StackTrace);
		}
	}

	private static Dictionary<string, int> GetParentContainerIds(ComplianceItemContainer container)
	{
		List<ComplianceItemContainer> ancestors = container.Ancestors;
		Dictionary<string, int> dictionary = new Dictionary<string, int>();
		dictionary.Add(container.Id, 0);
		int num = 1;
		if (ancestors != null)
		{
			foreach (ComplianceItemContainer item in ancestors)
			{
				dictionary.Add(item.Id, num++);
			}
		}
		return dictionary;
	}

	private static void DoAudit(SPListItem item, string objType, string operation, Guid objId, string scope)
	{
		string format = "<Root>\r\n                <ObjectType>{0}</ObjectType>\r\n                <Operation>{1}</Operation>\r\n                <Id>{2}</Id>\r\n                <Scope>{3}</Scope>\r\n                </Root>";
		string xmlData = string.Format(CultureInfo.InvariantCulture, format, SPComplianceUtility.XmlEncode(objType), SPComplianceUtility.XmlEncode(operation), objId.ToString(), SPComplianceUtility.XmlEncode(scope));
		item.Audit.WriteAuditEvent(Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditEventPolicyObjectOperation), objType, xmlData);
	}

	private static void ValidateCallerAndThrow()
	{
		string text = ValidateCaller();
		if (!string.IsNullOrEmpty(text))
		{
			ULS.SendTraceTag(5890145u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, text);
			throw new UnauthorizedAccessException(text);
		}
	}

	private static string ValidateCaller()
	{
		if (SPAppRequestContext.Current == null)
		{
			return Utility.GetResourceString(PolicyResourceManager.Ids.IPUnifiedPolicySync_ValidateCaller_AppContextNull);
		}
		if (!IsAppWithFullControl())
		{
			return Utility.GetResourceString(PolicyResourceManager.Ids.IPUnifiedPolicySync_ValidateCaller_NoFullControl);
		}
		SPAppPrincipal appPrincipal = SPAppRequestContext.Current.GetAppPrincipal(SPServiceContext.Current);
		if (appPrincipal == null)
		{
			return Utility.GetResourceString(PolicyResourceManager.Ids.IPUnifiedPolicySync_ValidateCaller_NullPrincipal);
		}
		string appPrincipalFromAppId = GetAppPrincipalFromAppId(appPrincipal.NameIdentifier);
		if (string.IsNullOrEmpty(appPrincipalFromAppId) || string.Compare(appPrincipalFromAppId.ToLowerInvariant(), "00000007-0000-0ff1-ce00-000000000000", StringComparison.OrdinalIgnoreCase) != 0)
		{
			return Utility.GetResourceString(PolicyResourceManager.Ids.IPUnifiedPolicySync_ValidateCaller_InsufficientPermissions);
		}
		return string.Empty;
	}

	private static string GetAppPrincipalFromAppId(string appIdentifier)
	{
		if (string.IsNullOrEmpty(appIdentifier))
		{
			return string.Empty;
		}
		string[] array = appIdentifier.Split(new char[1] { '@' }, StringSplitOptions.None);
		if (array.Length > 0)
		{
			return array[0].Trim();
		}
		return string.Empty;
	}

	private static bool IsAppWithFullControl()
	{
		SPAppRequestContext current = SPAppRequestContext.Current;
		SPAppPrincipalTenantPermissionInfo tenantPermissionInfo = current.GetTenantPermissionInfo(SPServiceContext.Current, new Guid("f81d8446-53a4-4752-a2d4-834f87a2e267"));
		if (tenantPermissionInfo != null)
		{
			byte[] permBinary = tenantPermissionInfo.GetPermBinary();
			if (permBinary != null)
			{
				int num = BitConverter.ToInt32(permBinary, 0);
				return num == 5;
			}
		}
		return false;
	}

	public static SPPolicyDefinition CreatePolicyDefinition()
	{
		return new SPPolicyDefinition();
	}

	public void UpdatePolicyDefinition(SPPolicyDefinition policyDefinition)
	{
		if (policyDefinition == null)
		{
			throw new SPPerObjectPolicyException("policyDefinition cannot be null");
		}
		Validate(policyDefinition);
		try
		{
			SPListItem sPListItem = null;
			sPListItem = ((policyDefinition.ObjectState != ChangeType.Add) ? GetPolicyDefinitionListItem(policyDefinition.Identity, ThrowIfNull: true) : PolicyDefinitionsList.Items.Add());
			FillListItem(sPListItem, policyDefinition);
			DoAudit(sPListItem, Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditObject_PolicyDefinition), (policyDefinition.ObjectState == ChangeType.Add) ? Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditOperation_Create) : Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditOperation_Update), policyDefinition.Identity, string.Empty);
			sPListItem.Update();
			ULS.SendTraceTag(5284502u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Updated Policy Definition with Id: {0}", policyDefinition.Identity);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4334033u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Error updating policy definition: {0}", ex.ToString());
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_ErrorUpdatePolicyDefinition, policyDefinition.Identity), ex);
		}
	}

	public PolicyDefinitionConfig GetPolicyDefinition(Guid policyDefinitionId, bool throwIfNull = true)
	{
		SPListItem policyDefinitionListItem = GetPolicyDefinitionListItem(policyDefinitionId, throwIfNull);
		if (policyDefinitionListItem == null)
		{
			return null;
		}
		return GetPolicyDefinition(policyDefinitionListItem);
	}

	public SPPolicyDefinition GetSPPolicyDefinition(Guid policyDefinitionId)
	{
		if (policyDefinitionId == Guid.Empty)
		{
			return null;
		}
		return GetPolicyDefinition(policyDefinitionId, throwIfNull: false) as SPPolicyDefinition;
	}

	public PolicyDefinitionConfig GetPolicyDefinition(int listItemId)
	{
		return GetPolicyDefinition(GetPolicyDefinitionListItem(listItemId));
	}

	public void DeletePolicyDefinition(Guid policyDefinitionId)
	{
		SPListItem policyDefinitionListItem = GetPolicyDefinitionListItem(policyDefinitionId, ThrowIfNull: true);
		DoAudit(policyDefinitionListItem, Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditObject_PolicyDefinition), Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditOperation_Delete), policyDefinitionId, string.Empty);
		try
		{
			policyDefinitionListItem.Delete();
		}
		catch (Exception innerException)
		{
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_ErrorDeletePolicyDefinition), innerException);
		}
	}

	public List<SPPolicyDefinition> GetPolicyDefinitions(PolicyScenario scenario, PolicySource source)
	{
		SPListItemCollection listItems = GetListItems(PolicyDefinitionsList, IPFieldIds.Scenario, scenario.ToString(), IPFieldIds.Source, source.ToString());
		return GetPolicyDefinitions(listItems);
	}

	public List<SPPolicyDefinition> GetPolicyDefinitions(PolicyScenario scenario)
	{
		SPListItemCollection listItems = GetListItems(PolicyDefinitionsList, IPFieldIds.Scenario, scenario.ToString());
		return GetPolicyDefinitions(listItems);
	}

	private List<SPPolicyDefinition> GetPolicyDefinitions(PolicySource source)
	{
		SPListItemCollection listItems = GetListItems(PolicyDefinitionsList, IPFieldIds.Source, source.ToString());
		return GetPolicyDefinitions(listItems);
	}

	protected override bool IsPermanentException(Exception exception)
	{
		if (exception is SPPermanentPolicyException || exception is SPPerObjectPolicyException)
		{
			return true;
		}
		return false;
	}

	protected override bool IsTransientException(Exception exception)
	{
		if (exception is FileNotFoundException || exception is SPTransientPolicyException)
		{
			return true;
		}
		return false;
	}

	public List<SPPolicyDefinition> GetPolicyDefinitions_Client(int scenario)
	{
		return GetPolicyDefinitions((PolicyScenario)scenario);
	}

	private void FillListItem(SPListItem listItem, SPPolicyDefinition policyDefinition)
	{
		if (listItem == null)
		{
			throw new SPPerObjectPolicyException("listItem");
		}
		if (policyDefinition == null)
		{
			throw new SPPerObjectPolicyException("policyDefinition");
		}
		if (policyDefinition.ObjectState == ChangeType.Add)
		{
			if (policyDefinition.Identity == Guid.Empty)
			{
				policyDefinition.Identity = Guid.NewGuid();
			}
			if (!policyDefinition.WhenCreatedUTC.HasValue)
			{
				policyDefinition.WhenCreatedUTC = DateTime.UtcNow;
			}
		}
		if (!policyDefinition.WhenChangedUTC.HasValue)
		{
			policyDefinition.WhenChangedUTC = DateTime.UtcNow;
		}
		policyDefinition.Workload = SPComplianceUtility.GetPolicyAndRuleWorkload();
		listItem[IPFieldIds.PolicyDefinitionId] = policyDefinition.Identity.ToString();
		listItem[IPFieldIds.PolicyDefinitionName] = policyDefinition.Name;
		listItem[IPFieldIds.PolicyDefinitionDescription] = policyDefinition.Description;
		listItem[IPFieldIds.PolicyDefinition_DefaultRuleId] = GetLookupIdByGuid(policyDefinition.DefaultPolicyRuleConfigId, PolicyRulesList, IPFieldIds.RuleId);
		listItem[IPFieldIds.Scenario] = policyDefinition.Scenario;
		listItem[IPFieldIds.Mode] = policyDefinition.Mode;
		listItem[IPFieldIds.Source] = policyDefinition.Source;
		listItem[IPFieldIds.WorkLoad] = policyDefinition.Workload;
		listItem[IPFieldIds.Comment] = policyDefinition.Comment;
		listItem[IPFieldIds.Version] = ((Guid)policyDefinition.Version/*cast due to .constrained prefix*/).ToString();
		listItem[IPFieldIds.Enabled] = policyDefinition.Enabled;
		listItem[IPFieldIds.CreatedBy] = policyDefinition.CreatedBy;
		listItem[IPFieldIds.LastModifiedBy] = policyDefinition.LastModifiedBy;
		listItem["Created"] = policyDefinition.WhenCreatedUTC;
		listItem["Modified"] = policyDefinition.WhenChangedUTC;
		listItem[IPFieldIds.PolicyPriority] = policyDefinition.Priority;
	}

	private void FillFromListItem(SPListItem listItem, SPPolicyDefinition policyDefinition)
	{
		if (listItem == null)
		{
			throw new SPPerObjectPolicyException("listItem");
		}
		if (policyDefinition == null)
		{
			throw new SPPerObjectPolicyException("policyDefinition");
		}
		policyDefinition.Identity = SPComplianceUtility.GetGuidFromListItem(listItem[IPFieldIds.PolicyDefinitionId]);
		policyDefinition.Name = listItem[IPFieldIds.PolicyDefinitionName] as string;
		policyDefinition.Description = listItem[IPFieldIds.PolicyDefinitionDescription] as string;
		policyDefinition.DefaultPolicyRuleConfigId = GetNullableGuidByLookupId(listItem[IPFieldIds.PolicyDefinition_DefaultRuleId], PolicyRulesList, IPFieldInternalNames.PolicyRuleId);
		policyDefinition.Scenario = SPComplianceUtility.GetEnumValueFromListItem<PolicyScenario>(listItem[IPFieldIds.Scenario] as string);
		policyDefinition.Mode = SPComplianceUtility.GetEnumValueFromListItem<Mode>(listItem[IPFieldIds.Mode] as string);
		policyDefinition.Source = SPComplianceUtility.GetEnumValueFromListItem<PolicySource>(listItem[IPFieldIds.Source] as string);
		policyDefinition.Workload = SPComplianceUtility.GetEnumValueFromListItem<Workload>(listItem[IPFieldIds.WorkLoad] as string);
		policyDefinition.Comment = listItem[IPFieldIds.Comment] as string;
		Guid? nullableGuidFromListItem = SPComplianceUtility.GetNullableGuidFromListItem(listItem[IPFieldIds.Version]);
		policyDefinition.Version = (nullableGuidFromListItem.HasValue ? ((PolicyVersion)nullableGuidFromListItem.GetValueOrDefault()) : null);
		policyDefinition.Enabled = SPComplianceUtility.GetValueFromListItem<bool>(listItem[IPFieldIds.Enabled]);
		policyDefinition.CreatedBy = listItem[IPFieldIds.CreatedBy] as string;
		policyDefinition.LastModifiedBy = listItem[IPFieldIds.LastModifiedBy] as string;
		policyDefinition.WhenCreatedUTC = (DateTime?)listItem["Created"];
		policyDefinition.WhenChangedUTC = (DateTime?)listItem["Modified"];
		policyDefinition.Priority = SPComplianceUtility.GetValueFromListItem<int>(listItem[IPFieldIds.PolicyPriority]);
		policyDefinition.ResetChangeTracking();
	}

	private void Validate(SPPolicyDefinition policyDefinition)
	{
		if (policyDefinition.DefaultPolicyRuleConfigId.HasValue && GetLookupIdByGuid(policyDefinition.DefaultPolicyRuleConfigId.Value, PolicyRulesList, IPFieldIds.RuleId) == null)
		{
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_PolicyRuleNotFound, policyDefinition.DefaultPolicyRuleConfigId));
		}
	}

	private List<SPPolicyDefinition> GetPolicyDefinitions(SPListItemCollection items)
	{
		if (items != null && items.Count > 0)
		{
			List<SPPolicyDefinition> list = new List<SPPolicyDefinition>();
			for (int i = 0; i < items.Count; i++)
			{
				SPPolicyDefinition sPPolicyDefinition = new SPPolicyDefinition();
				FillFromListItem(items[i], sPPolicyDefinition);
				list.Add(sPPolicyDefinition);
			}
			return list;
		}
		return null;
	}

	private SPListItem GetPolicyDefinitionListItem(Guid id, bool ThrowIfNull = false)
	{
		SPListItem listItem = GetListItem(PolicyDefinitionsList, IPFieldIds.PolicyDefinitionId, id.ToString());
		if (ThrowIfNull && listItem == null)
		{
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_PolicyDefinitionNotFound, id));
		}
		return listItem;
	}

	private SPListItem GetPolicyDefinitionListItem(int id, bool ThrowIfNull = false)
	{
		SPListItem itemById = PolicyDefinitionsList.GetItemById(id);
		if (ThrowIfNull && itemById == null)
		{
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_PolicyDefinitionNotFound, id));
		}
		return itemById;
	}

	private SPPolicyDefinition GetPolicyDefinition(SPListItem listItem)
	{
		SPPolicyDefinition sPPolicyDefinition = new SPPolicyDefinition();
		FillFromListItem(listItem, sPPolicyDefinition);
		return sPPolicyDefinition;
	}

	public static SPPolicyBinding CreatePolicyBinding()
	{
		return new SPPolicyBinding();
	}

	public void UpdatePolicyBinding(SPPolicyBinding policyBinding)
	{
		if (policyBinding == null)
		{
			throw new SPPerObjectPolicyException("policyBinding");
		}
		Validate(policyBinding);
		try
		{
			SPListItem sPListItem = null;
			sPListItem = ((policyBinding.ObjectState != ChangeType.Add) ? GetPolicyBindingListItem(policyBinding.Identity, ThrowIfNull: true) : PolicyBindingsList.Items.Add());
			FillListItem(sPListItem, policyBinding);
			DoAudit(sPListItem, Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditObject_PolicyBinding), (policyBinding.ObjectState == ChangeType.Add) ? Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditOperation_Create) : Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditOperation_Update), policyBinding.Identity, policyBinding.Scope);
			sPListItem.Update();
			PolicyDefinitionConfig policyDefinition = GetPolicyDefinition(policyBinding.PolicyDefinitionConfigId, throwIfNull: false);
			if (policyDefinition != null && policyDefinition.Scenario == PolicyScenario.Dlp && !IsSPOOrHybrid())
			{
				EnableTaskRecurrence(PolicyScenario.Dlp);
			}
			ULS.SendTraceTag(5284503u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Updated Policy Binding with Id: {0}", policyBinding.Identity);
		}
		catch (Exception innerException)
		{
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_ErrorUpdatePolicyBinding, policyBinding.Identity), innerException);
		}
	}

	public PolicyBindingConfig GetPolicyBinding(Guid policyBindingId, bool throwIfNull = true)
	{
		SPListItem policyBindingListItem = GetPolicyBindingListItem(policyBindingId, throwIfNull);
		if (policyBindingListItem == null)
		{
			return null;
		}
		return GetPolicyBinding(policyBindingListItem);
	}

	public SPPolicyBinding GetSPPolicyBinding(Guid policyBindingId)
	{
		return GetPolicyBinding(policyBindingId, throwIfNull: false) as SPPolicyBinding;
	}

	public PolicyBindingConfig GetPolicyBinding(int listItemId)
	{
		return GetPolicyBinding(GetPolicyBindingListItem(listItemId));
	}

	public void DeletePolicyBinding(Guid policyBindingId)
	{
		SPListItem policyBindingListItem = GetPolicyBindingListItem(policyBindingId, ThrowIfNull: true);
		DoAudit(policyBindingListItem, Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditObject_PolicyBinding), Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditOperation_Delete), policyBindingId, string.Empty);
		try
		{
			policyBindingListItem.Delete();
		}
		catch (Exception innerException)
		{
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_ErrorDeletePolicyBinding), innerException);
		}
	}

	public PolicyBindingConfig GetEffectiveRetentionBinding(ComplianceItemContainer container)
	{
		Dictionary<string, int> parentContainerIds = GetParentContainerIds(container);
		SPListItemCollection policyBindingListItems = GetPolicyBindingListItems(parentContainerIds.Keys);
		PolicyBindingConfig result = null;
		int num = int.MaxValue;
		for (int i = 0; i < policyBindingListItems.Count; i++)
		{
			SPPolicyBinding sPPolicyBinding = new SPPolicyBinding();
			FillFromListItem(policyBindingListItems[i], sPPolicyBinding);
			int num2 = parentContainerIds[sPPolicyBinding.Scope];
			if (num < num2)
			{
				continue;
			}
			if (!sPPolicyBinding.IsExempt)
			{
				SPPolicyDefinition sPPolicyDefinition = GetSPPolicyDefinition(sPPolicyBinding.PolicyDefinitionConfigId);
				if (sPPolicyDefinition == null || sPPolicyDefinition.Scenario != PolicyScenario.Retention)
				{
					continue;
				}
			}
			if (num == num2)
			{
				throw new SPPerObjectPolicyException("Multiple Retention bindings for the same scope is not allowed");
			}
			num = num2;
			result = sPPolicyBinding;
		}
		return result;
	}

	public void UpdateStatus(PolicyBindingConfig binding)
	{
		if (binding == null)
		{
			throw new SPPerObjectPolicyException("binding cannot be null");
		}
		if (!(binding is SPPolicyBinding policyBinding))
		{
			ULS.SendTraceTag(4297107u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "SiteLevelPolicy: Update Status failed as SPPolicyBinding is null");
		}
		else
		{
			UpdatePolicyBinding(policyBinding);
		}
	}

	public void CleanUp()
	{
		if (ShouldCleanup())
		{
			CleanUpBindings();
			CleanUpAssociations();
			UpdateLastCleanUpTime();
		}
	}

	private bool ShouldCleanup()
	{
		DateTime dateTime = DateTime.MinValue;
		object obj = policyStoreWeb.AllProperties.ContainsKey("ip_LastScopeScleanUp");
		if (obj is DateTime)
		{
			dateTime = (DateTime)obj;
		}
		if (DateTime.UtcNow - dateTime > TimeSpan.FromDays(30.0))
		{
			return true;
		}
		return false;
	}

	private void UpdateLastCleanUpTime()
	{
		policyStoreWeb.AllProperties["ip_LastScopeScleanUp"] = DateTime.UtcNow;
		policyStoreWeb.Update();
	}

	private void CleanUpBindings()
	{
		CleanUpScopes(PolicyBindingsList, IPFieldIds.PolicyBinding_Scope, IPFieldInternalNames.PolicyScope, "");
	}

	private void CleanUpAssociations()
	{
		string query = string.Format(CultureInfo.InvariantCulture, "<Where><Eq><FieldRef Name='{0}' /> <Value Type='Text'>{1}</Value></Eq></Where>", new object[2]
		{
			IPFieldIds.PolicyAssociation_AssociationType,
			AssociationType.SPSiteCollection
		});
		CleanUpScopes(PolicyAssociationsList, IPFieldIds.PolicyBinding_Scope, IPFieldInternalNames.PolicyScope, query);
	}

	private static void CleanUpScopes(SPList list, Guid scopeField, string scopeFieldInternalName, string query)
	{
		DoBulkOperation(list, query, string.Format(CultureInfo.InvariantCulture, "<FieldRef ID='{0}' />", new object[1] { scopeField }), delegate(BatchXmlWriter batchWriter, SPListItem item)
		{
			SPContainerId sPContainerId = null;
			SPContainerId newContainerId = null;
			bool flag = false;
			bool flag2 = false;
			string text = null;
			string text2 = null;
			try
			{
				text = item[scopeField] as string;
				sPContainerId = SPContainerId.Create(text);
				flag = ValidateAndGetNewContainerId(sPContainerId, out newContainerId);
				if (flag)
				{
					text2 = newContainerId.ToString();
					flag2 = string.Compare(text, text2, StringComparison.OrdinalIgnoreCase) == 0;
				}
			}
			catch (Exception)
			{
			}
			if (!flag)
			{
				ULS.SendTraceTag(4297108u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "SiteLevelPolicy: Deleteting object since scope is invalid. Scope: {0}", text);
				batchWriter.StartMethod("Delete");
				batchWriter.SetList(list.ID);
				batchWriter.SetVar("Cmd", "Delete");
				batchWriter.SetVar("ID", item.ID.ToString(CultureInfo.InvariantCulture));
				batchWriter.EndMethod();
				return true;
			}
			if (!flag2)
			{
				batchWriter.StartMethod("Update");
				batchWriter.SetList(list.ID);
				batchWriter.SetVar("Cmd", "Save");
				batchWriter.SetVar("ID", item.ID.ToString(CultureInfo.InvariantCulture));
				batchWriter.SetVar(scopeFieldInternalName, text2);
				batchWriter.EndMethod();
				return true;
			}
			return false;
		});
	}

	private static bool ValidateAndGetNewContainerId(SPContainerId containerId, out SPContainerId newContainerId)
	{
		SPComplianceItemContainer itemContainer;
		return SPComplianceUtility.ResolveContainerId(containerId, throwOnError: false, validateOnly: true, out newContainerId, out itemContainer);
	}

	private void FillListItem(SPListItem listItem, SPPolicyBinding policyBinding)
	{
		if (listItem == null)
		{
			throw new SPPerObjectPolicyException("listItem cannot be null");
		}
		if (policyBinding == null)
		{
			throw new SPPerObjectPolicyException("policyBinding cannot be null");
		}
		if (policyBinding.ObjectState == ChangeType.Add)
		{
			if (policyBinding.Identity == Guid.Empty)
			{
				policyBinding.Identity = Guid.NewGuid();
			}
			if (policyBinding.WhenCreatedUTC == DateTime.MinValue)
			{
				policyBinding.WhenCreatedUTC = DateTime.UtcNow;
			}
			if (policyBinding.WhenChangedUTC == DateTime.MinValue)
			{
				policyBinding.WhenChangedUTC = DateTime.UtcNow;
			}
		}
		if (policyBinding.WhenChangedUTC == DateTime.MinValue)
		{
			policyBinding.WhenChangedUTC = DateTime.UtcNow;
		}
		listItem[IPFieldIds.PolicyBindingId] = policyBinding.Identity.ToString();
		listItem[IPFieldIds.PolicyBindingName] = policyBinding.Name;
		listItem[IPFieldIds.PolicyBinding_PolicyDefinitionId] = GetLookupIdByGuid(policyBinding.PolicyDefinitionConfigId, PolicyDefinitionsList, IPFieldIds.PolicyDefinitionId);
		listItem[IPFieldIds.PolicyBinding_Scope] = policyBinding.Scope;
		listItem[IPFieldIds.PolicyBinding_BindingType] = policyBinding.BindingType;
		listItem[IPFieldIds.PolicyBinding_PolicyAssociationId] = GetLookupIdByGuid(policyBinding.PolicyAssociationConfigId, PolicyAssociationsList, IPFieldIds.PolicyAssociationId);
		listItem[IPFieldIds.PolicyBinding_PolicyRuleId] = GetLookupIdByGuid(policyBinding.PolicyRuleConfigId, PolicyRulesList, IPFieldIds.RuleId);
		listItem[IPFieldIds.PolicyExempt] = policyBinding.IsExempt;
		listItem[IPFieldIds.Source] = policyBinding.Source;
		listItem[IPFieldIds.WorkLoad] = policyBinding.Workload;
		listItem[IPFieldIds.Version] = ((Guid)policyBinding.Version/*cast due to .constrained prefix*/).ToString();
		if (policyBinding.WhenAppliedUTC != DateTime.MinValue)
		{
			listItem[IPFieldIds.LastApplied] = policyBinding.WhenAppliedUTC;
		}
		listItem[IPFieldIds.Status] = policyBinding.PolicyApplyStatus;
		listItem["Created"] = policyBinding.WhenCreatedUTC;
		listItem["Modified"] = policyBinding.WhenChangedUTC;
		listItem[IPFieldIds.Mode] = policyBinding.Mode;
	}

	private void FillFromListItem(SPListItem listItem, SPPolicyBinding policyBinding)
	{
		if (listItem == null)
		{
			throw new SPPerObjectPolicyException("listItem cannot be null");
		}
		if (policyBinding == null)
		{
			throw new SPPerObjectPolicyException("policyBinding cannot be null");
		}
		policyBinding.Identity = SPComplianceUtility.GetGuidFromListItem(listItem[IPFieldIds.PolicyBindingId]);
		policyBinding.Name = listItem[IPFieldIds.PolicyBindingName] as string;
		policyBinding.PolicyDefinitionConfigId = GetNullableGuidByLookupId(listItem[IPFieldIds.PolicyBinding_PolicyDefinitionId], PolicyDefinitionsList, IPFieldInternalNames.PolicyDefinitionId).GetValueOrDefault();
		policyBinding.Scope = listItem[IPFieldIds.PolicyBinding_Scope] as string;
		policyBinding.BindingType = SPComplianceUtility.GetEnumValueFromListItem<PolicyBindingTypes>(listItem[IPFieldIds.PolicyBinding_BindingType] as string);
		policyBinding.PolicyAssociationConfigId = GetNullableGuidByLookupId(listItem[IPFieldIds.PolicyBinding_PolicyAssociationId], PolicyAssociationsList, IPFieldInternalNames.PolicyAssociationId);
		policyBinding.PolicyRuleConfigId = GetNullableGuidByLookupId(listItem[IPFieldIds.PolicyBinding_PolicyRuleId], PolicyRulesList, IPFieldInternalNames.PolicyRuleId);
		policyBinding.IsExempt = SPComplianceUtility.GetValueFromListItem<bool>(listItem[IPFieldIds.PolicyExempt]);
		policyBinding.Source = SPComplianceUtility.GetEnumValueFromListItem<PolicySource>(listItem[IPFieldIds.Source] as string);
		policyBinding.Workload = SPComplianceUtility.GetEnumValueFromListItem<Workload>(listItem[IPFieldIds.WorkLoad] as string);
		((PolicyBindingConfig)policyBinding).Scope.Workload = policyBinding.Workload;
		Guid? nullableGuidFromListItem = SPComplianceUtility.GetNullableGuidFromListItem(listItem[IPFieldIds.Version]);
		policyBinding.Version = (nullableGuidFromListItem.HasValue ? ((PolicyVersion)nullableGuidFromListItem.GetValueOrDefault()) : null);
		policyBinding.WhenAppliedUTC = SPComplianceUtility.GetValueFromListItem<DateTime>(listItem[IPFieldIds.LastApplied]);
		policyBinding.PolicyApplyStatus = SPComplianceUtility.GetEnumValueFromListItem<PolicyApplyStatus>(listItem[IPFieldIds.Status] as string);
		policyBinding.WhenCreatedUTC = SPComplianceUtility.GetValueFromListItem<DateTime>(listItem["Created"]);
		policyBinding.WhenChangedUTC = SPComplianceUtility.GetValueFromListItem<DateTime>(listItem["Modified"]);
		policyBinding.Mode = SPComplianceUtility.GetEnumValueFromListItem<Mode>(listItem[IPFieldIds.Mode] as string);
		policyBinding.ResetChangeTracking();
	}

	private void Validate(SPPolicyBinding policyBinding)
	{
		if (policyStoreContext == PolicyStoreContext.SyncEngine)
		{
			return;
		}
		if (!SPComplianceUtility.IsSPContainerId(policyBinding.Scope))
		{
			if (!string.IsNullOrWhiteSpace(policyBinding.Scope))
			{
				return;
			}
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_BindingInvalidScope));
		}
		SPContainerId sPContainerId = SPContainerId.Create(policyBinding.Scope);
		Validate(sPContainerId);
		PolicyDefinitionConfig sPPolicyDefinition = GetSPPolicyDefinition(policyBinding.PolicyDefinitionConfigId);
		if (sPPolicyDefinition != null)
		{
			if (sPPolicyDefinition.Scenario != PolicyScenario.Retention)
			{
				return;
			}
			if (!policyBinding.PolicyAssociationConfigId.HasValue)
			{
				throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_ErrorNullPolicyAssociationInBinding));
			}
			Guid value = policyBinding.PolicyAssociationConfigId.Value;
			if (!(GetPolicyAssociation(value, throwIfNull: false) is SPPolicyAssociation sPPolicyAssociation))
			{
				throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_ErrorRetrievePolicyAssociation, policyBinding.PolicyAssociationConfigId));
			}
			if (sPPolicyAssociation.AssociationType == AssociationType.SPSiteCollection)
			{
				SPContainerId sPContainerId2 = SPContainerId.Create(sPPolicyAssociation.Scope);
				if (sPContainerId2.SiteUrl != sPContainerId.SiteUrl)
				{
					throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_BindingAssociationScopeMismatch));
				}
			}
			if (!sPPolicyAssociation.AllowOverride)
			{
				throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_BindingAssociationDoesNotAllowOverride));
			}
			SPListItem retentionPolicyBindingListItemForScope = GetRetentionPolicyBindingListItemForScope(policyBinding.Scope);
			if (retentionPolicyBindingListItemForScope != null && SPComplianceUtility.GetGuidFromListItem(retentionPolicyBindingListItemForScope[IPFieldIds.PolicyBindingId]) != policyBinding.Identity && SPComplianceUtility.GetEnumValueFromListItem<Workload>(retentionPolicyBindingListItemForScope[IPFieldIds.WorkLoad]) == policyBinding.Workload)
			{
				throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_BindingDuplicateScope));
			}
			if (!policyBinding.IsExempt && policyBinding.PolicyRuleConfigId.HasValue && GetLookupIdByGuid(policyBinding.PolicyRuleConfigId, PolicyRulesList, IPFieldIds.RuleId) == null)
			{
				throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_BindingErrorRetrievingRule));
			}
		}
		else if (!policyBinding.IsExempt)
		{
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_ErrorRetrievePolicyDefinition, policyBinding.PolicyDefinitionConfigId));
		}
	}

	private static bool Validate(SPContainerId containerId)
	{
		SPContainerId newContainerId;
		SPComplianceItemContainer itemContainer;
		return SPComplianceUtility.ResolveContainerId(containerId, throwOnError: true, validateOnly: true, out newContainerId, out itemContainer);
	}

	private SPListItem GetPolicyBindingListItem(Guid id, bool ThrowIfNull = false)
	{
		SPListItem listItem = GetListItem(PolicyBindingsList, IPFieldIds.PolicyBindingId, id.ToString());
		if (ThrowIfNull && listItem == null)
		{
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_PolicyBindingNotFound, id));
		}
		return listItem;
	}

	private SPListItem GetPolicyBindingListItem(int id, bool ThrowIfNull = false)
	{
		SPListItem itemById = PolicyBindingsList.GetItemById(id);
		if (ThrowIfNull && itemById == null)
		{
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_PolicyBindingNotFound, id));
		}
		return itemById;
	}

	private SPPolicyBinding GetPolicyBinding(SPListItem listItem)
	{
		SPPolicyBinding sPPolicyBinding = new SPPolicyBinding();
		FillFromListItem(listItem, sPPolicyBinding);
		return sPPolicyBinding;
	}

	private SPListItem GetRetentionPolicyBindingListItemForScope(string containerId)
	{
		SPListItemCollection listItems = GetListItems(PolicyBindingsList, IPFieldIds.PolicyBinding_Scope, containerId);
		if (listItems == null)
		{
			return null;
		}
		foreach (SPListItem item in listItems)
		{
			Guid valueOrDefault = GetNullableGuidByLookupId(item[IPFieldIds.PolicyBinding_PolicyDefinitionId], PolicyDefinitionsList, IPFieldInternalNames.PolicyDefinitionId).GetValueOrDefault();
			SPPolicyDefinition sPPolicyDefinition = GetSPPolicyDefinition(valueOrDefault);
			if (sPPolicyDefinition != null && sPPolicyDefinition.Scenario == PolicyScenario.Retention)
			{
				return item;
			}
		}
		return null;
	}

	private SPListItemCollection GetPolicyBindingListItems(IEnumerable<string> scopes)
	{
		SPQuery sPQuery = new SPQuery();
		string format = " <Eq> <FieldRef ID='{0}' /> <Value Type='Text'>{1}</Value> </Eq>";
		StringBuilder stringBuilder = new StringBuilder();
		bool flag = false;
		foreach (string scope in scopes)
		{
			if (flag)
			{
				stringBuilder.Insert(0, " <Or> ");
			}
			stringBuilder.AppendFormat(format, IPFieldIds.PolicyBinding_Scope, scope);
			if (flag)
			{
				stringBuilder.Append(" </Or> ");
			}
			flag = true;
		}
		stringBuilder.Insert(0, "<Where> ");
		stringBuilder.Append(" </Where>");
		sPQuery.Query = stringBuilder.ToString();
		return PolicyBindingsList.GetItems(sPQuery);
	}

	private IEnumerable<PolicyBindingConfig> GetBindingsForPolicyDefinition(Guid policyDefinitionId)
	{
		SPListItem policyDefinitionListItem = GetPolicyDefinitionListItem(policyDefinitionId);
		if (policyDefinitionListItem == null)
		{
			return null;
		}
		SPListItemCollection lookupListItems = GetLookupListItems(PolicyBindingsList, IPFieldIds.PolicyBinding_PolicyDefinitionId, policyDefinitionListItem.ID);
		List<PolicyBindingConfig> list = new List<PolicyBindingConfig>();
		if (lookupListItems != null && lookupListItems.Count > 0)
		{
			foreach (SPListItem item in lookupListItems)
			{
				SPPolicyBinding policyBinding = GetPolicyBinding(item);
				if (policyBinding != null)
				{
					list.Add(policyBinding);
				}
			}
		}
		return list;
	}

	private IEnumerable<PolicyBindingConfig> GetBindingsForScopes(IEnumerable<string> scopes)
	{
		List<PolicyBindingConfig> list = new List<PolicyBindingConfig>();
		if (scopes == null || scopes.Count() == 0)
		{
			return list;
		}
		SPListItemCollection policyBindingListItems = GetPolicyBindingListItems(scopes);
		for (int i = 0; i < policyBindingListItems.Count; i++)
		{
			SPPolicyBinding sPPolicyBinding = new SPPolicyBinding();
			FillFromListItem(policyBindingListItems[i], sPPolicyBinding);
			list.Add(sPPolicyBinding);
		}
		return list;
	}

	private Dictionary<int, IEnumerable<PolicyBindingConfig>> GetBindingsForContainer(ComplianceItemContainer itemContainer)
	{
		Dictionary<int, IEnumerable<PolicyBindingConfig>> dictionary = new Dictionary<int, IEnumerable<PolicyBindingConfig>>();
		if (itemContainer == null)
		{
			throw new ArgumentNullException("itemContainer is null.");
		}
		if (itemContainer is SPSiteComplianceItemContainer sPSiteComplianceItemContainer)
		{
			IEnumerable<PolicyBindingConfig> enumerable = FindPolicyBindingConfigsByScopes(new List<string> { itemContainer.Id });
			if (enumerable != null && enumerable.Any())
			{
				dictionary.Add(2147483644, enumerable);
			}
			IEnumerable<PolicyBindingConfig> enumerable2 = FindPolicyBindingConfigsByScopes(new List<string> { itemContainer.Template });
			if (enumerable != null && enumerable2.Any())
			{
				dictionary.Add(2147483645, enumerable2);
			}
			IEnumerable<PolicyBindingConfig> enumerable3 = FindPolicyBindingConfigsByScopes(new List<string> { "All" });
			foreach (PolicyBindingConfig item in enumerable3)
			{
				if (item.Workload == Workload.OneDriveForBusiness)
				{
					if (sPSiteComplianceItemContainer.Template == "MYSITE")
					{
						dictionary.Add(2147483646, new List<PolicyBindingConfig> { item });
						break;
					}
				}
				else if (!SPComplianceConstants.ExcludedSiteTemplates.Exists((string template) => string.Compare(template, SPComplianceUtility.GetTemplatePrefix(itemContainer.Template), StringComparison.CurrentCultureIgnoreCase) == 0))
				{
					dictionary.Add(2147483646, new List<PolicyBindingConfig> { item });
					break;
				}
			}
		}
		else if (itemContainer is SPWebComplianceItemContainer)
		{
			IEnumerable<PolicyBindingConfig> enumerable4 = FindPolicyBindingConfigsByScopes(new List<string> { itemContainer.Id });
			if (enumerable4 != null && enumerable4.Any())
			{
				dictionary.Add(0, enumerable4);
			}
		}
		return dictionary;
	}

	private PolicyAssociationConfig GetAssociationForContainer(ComplianceItemContainer itemContainer)
	{
		if (itemContainer == null)
		{
			throw new ArgumentNullException("itemContainer is null.");
		}
		PolicyAssociationConfig policyAssociationConfig = FindPolicyAssociationConfigByScope(itemContainer.Id);
		if (policyAssociationConfig != null)
		{
			return policyAssociationConfig;
		}
		policyAssociationConfig = FindPolicyAssociationConfigByScope(itemContainer.Template);
		if (policyAssociationConfig != null)
		{
			return policyAssociationConfig;
		}
		List<PolicyAssociationConfig> associationsForScope = GetAssociationsForScope("All");
		foreach (PolicyAssociationConfig item in associationsForScope)
		{
			if (item.Workload == Workload.OneDriveForBusiness)
			{
				if (itemContainer.Template == "MYSITE")
				{
					return item;
				}
			}
			else if (!SPComplianceConstants.ExcludedSiteTemplates.Exists((string template) => string.Compare(template, SPComplianceUtility.GetTemplatePrefix(itemContainer.Template), StringComparison.CurrentCultureIgnoreCase) == 0))
			{
				return item;
			}
		}
		return null;
	}

	public static SPPolicyAssociation CreatePolicyAssociation()
	{
		return new SPPolicyAssociation();
	}

	public void UpdatePolicyAssociation(SPPolicyAssociation policyAssociation)
	{
		if (policyAssociation == null)
		{
			throw new SPPerObjectPolicyException("policyAssociation cannot be null");
		}
		Validate(policyAssociation);
		try
		{
			SPListItem sPListItem = null;
			sPListItem = ((policyAssociation.ObjectState != ChangeType.Add) ? GetPolicyAssociationListItem(policyAssociation.Identity, ThrowIfNull: true) : PolicyAssociationsList.Items.Add());
			FillListItem(sPListItem, policyAssociation);
			DoAudit(sPListItem, Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditObject_PolicyAssociation), (policyAssociation.ObjectState == ChangeType.Add) ? Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditOperation_Create) : Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditOperation_Update), policyAssociation.Identity, policyAssociation.Scope);
			sPListItem.Update();
			EnableTaskRecurrence();
			ULS.SendTraceTag(5284504u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Updated Policy Association with Id: {0}", policyAssociation.Identity);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4334034u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Error updating policy association: {0}", ex.ToString());
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_ErrorUpdatePolicyAssociation, policyAssociation.Identity), ex);
		}
	}

	public PolicyAssociationConfig GetPolicyAssociation(Guid policyAssociationId, bool throwIfNull = true)
	{
		SPListItem policyAssociationListItem = GetPolicyAssociationListItem(policyAssociationId, throwIfNull);
		if (policyAssociationListItem == null)
		{
			return null;
		}
		return GetPolicyAssociation(policyAssociationListItem);
	}

	public SPPolicyAssociation GetSPPolicyAssociation(Guid policyAssociationId)
	{
		return GetPolicyAssociation(policyAssociationId, throwIfNull: false) as SPPolicyAssociation;
	}

	public bool HasPolicyAssociations(int policyListItemId)
	{
		string query = string.Format(CultureInfo.InvariantCulture, "<Where><Contains><FieldRef ID='{0}' LookupId=\"TRUE\" /><Value Type='LookupMulti'>{1}</Value></Contains></Where>", new object[2]
		{
			IPFieldIds.PolicyDefinitionIds,
			policyListItemId
		});
		SPListItemCollection items = PolicyAssociationsList.GetItems(new SPQuery
		{
			Query = query,
			RowLimit = 1u
		});
		if (items != null)
		{
			return items.Count > 0;
		}
		return false;
	}

	public PolicyAssociationConfig GetAssociationForContainer(string containerId)
	{
		SPListItem policyAssociationListItemForScope = GetPolicyAssociationListItemForScope(containerId);
		if (policyAssociationListItemForScope == null)
		{
			return null;
		}
		SPPolicyAssociation sPPolicyAssociation = new SPPolicyAssociation();
		FillFromListItem(policyAssociationListItemForScope, sPPolicyAssociation);
		return sPPolicyAssociation;
	}

	public List<PolicyAssociationConfig> GetAssociationsForScope(string scope)
	{
		List<PolicyAssociationConfig> list = new List<PolicyAssociationConfig>();
		SPListItemCollection policyAssociationListItemsForScope = GetPolicyAssociationListItemsForScope(scope);
		if (policyAssociationListItemsForScope == null)
		{
			return list;
		}
		foreach (SPListItem item in policyAssociationListItemsForScope)
		{
			SPPolicyAssociation sPPolicyAssociation = new SPPolicyAssociation();
			FillFromListItem(item, sPPolicyAssociation);
			list.Add(sPPolicyAssociation);
		}
		return list;
	}

	public SPPolicyAssociation GetSPPolicyAssociationForContainer(string containerId)
	{
		return GetAssociationForContainer(containerId) as SPPolicyAssociation;
	}

	public PolicyAssociationConfig GetAssociationForContainerOrTemplate(ComplianceItemContainer container)
	{
		return GetAssociationForContainer(container);
	}

	public SPPolicyAssociation GetPolicyAssociation(int listItemId)
	{
		return GetPolicyAssociation(GetPolicyAssociationListItem(listItemId, ThrowIfNull: true));
	}

	public void DeletePolicyAssociation(Guid policyAssociationId)
	{
		SPListItem policyAssociationListItem = GetPolicyAssociationListItem(policyAssociationId, ThrowIfNull: true);
		DoAudit(policyAssociationListItem, Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditObject_PolicyAssociation), Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditOperation_Delete), policyAssociationId, string.Empty);
		try
		{
			policyAssociationListItem.Delete();
		}
		catch (Exception innerException)
		{
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_ErrorDeletePolicyAssociation), innerException);
		}
	}

	private void FillListItem(SPListItem listItem, SPPolicyAssociation policyAssociation)
	{
		if (listItem == null)
		{
			throw new SPPerObjectPolicyException("listItem cannot be null");
		}
		if (policyAssociation == null)
		{
			throw new SPPerObjectPolicyException("policyAssociation cannot be null");
		}
		if (policyAssociation.ObjectState == ChangeType.Add && policyAssociation.Identity == Guid.Empty)
		{
			policyAssociation.Identity = Guid.NewGuid();
		}
		if (policyAssociation.WhenChangedUTC == DateTime.MinValue)
		{
			policyAssociation.WhenChangedUTC = DateTime.UtcNow;
		}
		listItem[IPFieldIds.PolicyAssociationId] = policyAssociation.Identity.ToString();
		listItem[IPFieldIds.PolicyAssociationName] = policyAssociation.Name;
		listItem[IPFieldIds.PolicyAssociationDescription] = policyAssociation.Description;
		listItem[IPFieldIds.PolicyAssociation_Scope] = policyAssociation.Scope;
		listItem[IPFieldIds.PolicyAssociation_DefaultPolicyDefinitionId] = GetLookupIdByGuid(policyAssociation.DefaultPolicyDefinitionConfigId, PolicyDefinitionsList, IPFieldIds.PolicyDefinitionId);
		listItem[IPFieldIds.PolicyAssociation_AllowOverride] = policyAssociation.AllowOverride;
		listItem[IPFieldIds.PolicyAssociation_AssociationType] = policyAssociation.AssociationType;
		listItem[IPFieldIds.PolicyDefinitionIds] = GetMultiLookupFromPolicyIds(policyAssociation.PolicyDefinitionConfigIds);
		listItem[IPFieldIds.PolicyAssociation_AssociationType] = policyAssociation.AssociationType;
		listItem[IPFieldIds.Source] = policyAssociation.Source;
		listItem[IPFieldIds.WorkLoad] = policyAssociation.Workload;
		listItem[IPFieldIds.Comment] = policyAssociation.Comment;
		listItem[IPFieldIds.Version] = ((Guid)policyAssociation.Version/*cast due to .constrained prefix*/).ToString();
		if (policyAssociation.WhenAppliedUTC != DateTime.MinValue)
		{
			listItem[IPFieldIds.LastApplied] = policyAssociation.WhenAppliedUTC;
		}
		listItem[IPFieldIds.Status] = policyAssociation.PolicyApplyStatus;
		listItem["Created"] = policyAssociation.WhenCreatedUTC;
		listItem["Modified"] = policyAssociation.WhenChangedUTC;
	}

	private void FillFromListItem(SPListItem listItem, SPPolicyAssociation policyAssociation)
	{
		if (listItem == null)
		{
			throw new SPPerObjectPolicyException("listItem cannot be null");
		}
		if (policyAssociation == null)
		{
			throw new SPPerObjectPolicyException("policyAssociation cannot be null");
		}
		policyAssociation.Identity = SPComplianceUtility.GetGuidFromListItem(listItem[IPFieldIds.PolicyAssociationId]);
		policyAssociation.Name = listItem[IPFieldIds.PolicyAssociationName] as string;
		policyAssociation.Description = listItem[IPFieldIds.PolicyAssociationDescription] as string;
		policyAssociation.Scope = listItem[IPFieldIds.PolicyAssociation_Scope] as string;
		policyAssociation.DefaultPolicyDefinitionConfigId = GetNullableGuidByLookupId(listItem[IPFieldIds.PolicyAssociation_DefaultPolicyDefinitionId], PolicyDefinitionsList, IPFieldInternalNames.PolicyDefinitionId);
		policyAssociation.AllowOverride = SPComplianceUtility.GetValueFromListItem<bool>(listItem[IPFieldIds.PolicyAssociation_AllowOverride]);
		policyAssociation.PolicyDefinitionConfigIds = GetPolicyDefinitionIdsFromMultiLookup(listItem[IPFieldIds.PolicyDefinitionIds] as SPFieldLookupValueCollection);
		policyAssociation.AssociationType = SPComplianceUtility.GetEnumValueFromListItem<AssociationType>(listItem[IPFieldIds.PolicyAssociation_AssociationType] as string);
		policyAssociation.Source = SPComplianceUtility.GetEnumValueFromListItem<PolicySource>(listItem[IPFieldIds.Source] as string);
		policyAssociation.Workload = SPComplianceUtility.GetEnumValueFromListItem<Workload>(listItem[IPFieldIds.WorkLoad] as string);
		policyAssociation.Comment = listItem[IPFieldIds.Comment] as string;
		Guid? nullableGuidFromListItem = SPComplianceUtility.GetNullableGuidFromListItem(listItem[IPFieldIds.Version]);
		policyAssociation.Version = (nullableGuidFromListItem.HasValue ? ((PolicyVersion)nullableGuidFromListItem.GetValueOrDefault()) : null);
		policyAssociation.WhenAppliedUTC = SPComplianceUtility.GetValueFromListItem<DateTime>(listItem[IPFieldIds.LastApplied]);
		policyAssociation.PolicyApplyStatus = SPComplianceUtility.GetEnumValueFromListItem<PolicyApplyStatus>(listItem[IPFieldIds.Status] as string);
		policyAssociation.WhenCreatedUTC = SPComplianceUtility.GetValueFromListItem<DateTime>(listItem["Created"]);
		policyAssociation.WhenChangedUTC = SPComplianceUtility.GetValueFromListItem<DateTime>(listItem["Modified"]);
		policyAssociation.ResetChangeTracking();
	}

	private void EnableTaskRecurrence(PolicyScenario? scenario = null)
	{
		using SPDarTaskStore taskStore = new SPDarTaskStore(PolicyStoreWeb);
		if (EnableTaskRecurrence(taskStore, "Common.TaskGenerator"))
		{
			EnqueueTaskGeneratorTask();
		}
		string taskType = ((!scenario.HasValue || scenario.Value != PolicyScenario.Dlp) ? "Common.Retention" : "Common.DLPApplication");
		EnableTaskRecurrence(taskStore, taskType);
	}

	private static bool EnableTaskRecurrence(SPDarTaskStore taskStore, string taskType)
	{
		DarTaskAggregate darTaskAggregate = taskStore.FindDarTaskAggregate(taskType);
		if (darTaskAggregate == null)
		{
			ULS.SendTraceTag(6345737u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Error when enabling TaskRecurrence: Unable to find Task Aggregate for TaskType: {0}", taskType);
			return false;
		}
		if (darTaskAggregate.RecurrenceType == RecurrenceType.None)
		{
			ULS.SendTraceTag(6345738u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Enabling Recurrence for TaskType : {0}", taskType);
			darTaskAggregate.RecurrenceType = RecurrenceType.Recurrent;
			taskStore.SaveDarTaskAggregate(darTaskAggregate);
			return true;
		}
		ULS.SendTraceTag(6345739u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Recurrence for TaskType : {0} is already enabled", taskType);
		return false;
	}

	private void EnqueueTaskGeneratorTask()
	{
		SPDarTaskFactory sPDarTaskFactory = new SPDarTaskFactory(PolicyStoreWeb.Site.ContentDatabase);
		DarTask darTask = sPDarTaskFactory.CreateTask("Common.TaskGenerator");
		if (darTask != null)
		{
			SPDarTaskQueue sPDarTaskQueue = new SPDarTaskQueue(PolicyStoreWeb.Site.ContentDatabase);
			darTask.MinTaskScheduleTime = DateTime.UtcNow;
			darTask.TenantId = InternalGetLocalOrganizationId();
			darTask.TaskSynchronizationOption = TaskSynchronizationOption.Serialize;
			darTask.TaskSynchronizationKey = "Common.TaskGenerator";
			sPDarTaskQueue.Enqueue(darTask);
			ULS.SendTraceTag(6345740u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Enqueued a Task Generator Task");
		}
		else
		{
			ULS.SendTraceTag(6345741u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Error when Enqueueing a Task Generator Task: Task is null");
		}
	}

	private Guid[] GetPolicyDefinitionIdsFromMultiLookup(SPFieldLookupValueCollection value)
	{
		if (value == null)
		{
			return new Guid[0];
		}
		return value.Select((SPFieldLookupValue lookupValue) => GetGuidByLookupId(lookupValue, PolicyDefinitionsList, IPFieldInternalNames.PolicyDefinitionId)).ToArray();
	}

	private SPFieldLookupValueCollection GetMultiLookupFromPolicyIds(IEnumerable<Guid> guids)
	{
		SPFieldLookupValueCollection sPFieldLookupValueCollection = new SPFieldLookupValueCollection();
		if (guids != null)
		{
			sPFieldLookupValueCollection.AddRange(guids.Select((Guid guid) => new SPFieldLookupValue(GetPolicyDefinitionListItem(guid, ThrowIfNull: true).ID, string.Empty)));
		}
		return sPFieldLookupValueCollection;
	}

	private void Validate(SPPolicyAssociation policyAssociation)
	{
		if (policyAssociation.DefaultPolicyDefinitionConfigId.HasValue && !policyAssociation.PolicyDefinitionConfigIds.Contains(policyAssociation.DefaultPolicyDefinitionConfigId.Value))
		{
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_AssociationDefaultPolicyNotPresent));
		}
		if (!policyAssociation.AllowOverride)
		{
			if (!policyAssociation.DefaultPolicyDefinitionConfigId.HasValue)
			{
				throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_AssociationHasNoDefaultPolicy));
			}
			if (policyAssociation.PolicyDefinitionConfigIds.Count() != 1)
			{
				throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_AssociationWithNoOverrideHasMultiplePolicies));
			}
		}
		if (SPComplianceUtility.IsSPContainerId(policyAssociation.Scope))
		{
			policyAssociation.AssociationType = AssociationType.SPSiteCollection;
			SPContainerId sPContainerId = SPContainerId.Create(policyAssociation.Scope);
			if (sPContainerId.ContainerType != SPContainerType.Site)
			{
				throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_AssociationInvalidScope));
			}
			Validate(sPContainerId);
		}
		else
		{
			if (string.IsNullOrWhiteSpace(policyAssociation.Scope))
			{
				throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_AssociationInvalidTemplate));
			}
			if (string.Compare(policyAssociation.Scope, "All", StringComparison.InvariantCultureIgnoreCase) == 0)
			{
				if (policyAssociation.Workload == Workload.SharePoint)
				{
					policyAssociation.AssociationType = AssociationType.SPSiteCollection;
				}
				else if (policyAssociation.Workload == Workload.OneDriveForBusiness)
				{
					policyAssociation.AssociationType = AssociationType.SPTemplate;
				}
			}
			else
			{
				policyAssociation.AssociationType = AssociationType.SPTemplate;
			}
		}
		foreach (Guid policyDefinitionConfigId in policyAssociation.PolicyDefinitionConfigIds)
		{
			SPPolicyDefinition sPPolicyDefinition = GetPolicyDefinition(policyDefinitionConfigId, throwIfNull: false) as SPPolicyDefinition;
			if (sPPolicyDefinition == null)
			{
				throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_ErrorRetrievePolicyDefinition, policyDefinitionConfigId));
			}
		}
		SPListItem policyAssociationListItemForScope = GetPolicyAssociationListItemForScope(policyAssociation.Scope);
		if (policyAssociationListItemForScope != null && SPComplianceUtility.GetGuidFromListItem(policyAssociationListItemForScope[IPFieldIds.PolicyAssociationId]) != policyAssociation.Identity && SPComplianceUtility.GetEnumValueFromListItem<Workload>(policyAssociationListItemForScope[IPFieldIds.WorkLoad]) == policyAssociation.Workload)
		{
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_AssociationDuplicateScope));
		}
	}

	private SPListItem GetPolicyAssociationListItem(Guid id, bool ThrowIfNull = false)
	{
		SPListItem listItem = GetListItem(PolicyAssociationsList, IPFieldIds.PolicyAssociationId, id.ToString());
		if (ThrowIfNull && listItem == null)
		{
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_PolicyAssociationNotFound, id));
		}
		return listItem;
	}

	private SPListItem GetPolicyAssociationListItem(int id, bool ThrowIfNull = false)
	{
		SPListItem itemById = PolicyAssociationsList.GetItemById(id);
		if (ThrowIfNull && itemById == null)
		{
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_PolicyAssociationNotFound, id));
		}
		return itemById;
	}

	private SPListItem GetPolicyAssociationListItemForScope(string containerId)
	{
		return GetListItem(PolicyAssociationsList, IPFieldIds.PolicyAssociation_Scope, containerId);
	}

	private SPListItemCollection GetPolicyAssociationListItemsForScope(string scope)
	{
		return GetListItems(PolicyAssociationsList, IPFieldIds.PolicyAssociation_Scope, scope);
	}

	private SPPolicyAssociation GetPolicyAssociation(SPListItem listItem)
	{
		SPPolicyAssociation sPPolicyAssociation = new SPPolicyAssociation();
		FillFromListItem(listItem, sPPolicyAssociation);
		return sPPolicyAssociation;
	}

	public static SPPolicyRule CreatePolicyRule()
	{
		return new SPPolicyRule();
	}

	public void UpdatePolicyRule(SPPolicyRule policyRule)
	{
		if (policyRule == null)
		{
			throw new SPPerObjectPolicyException("policyRule is null");
		}
		Validate(policyRule);
		try
		{
			SPListItem sPListItem = null;
			sPListItem = ((policyRule.ObjectState != ChangeType.Add) ? GetPolicyRuleListItem(policyRule.Identity, ThrowIfNull: true) : PolicyRulesList.Items.Add());
			FillListItem(sPListItem, policyRule);
			DoAudit(sPListItem, Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditObject_PolicyRule), (policyRule.ObjectState == ChangeType.Add) ? Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditOperation_Create) : Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditOperation_Update), policyRule.Identity, string.Empty);
			sPListItem.Update();
			ULS.SendTraceTag(5284505u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Updated Policy Rule with Id: {0}", policyRule.Identity);
		}
		catch (Exception innerException)
		{
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_ErrorUpdatePolicyRule, policyRule.Identity), innerException);
		}
	}

	public SPPolicyRule GetPolicyRule(Guid policyRuleId, bool throwIfNull = true)
	{
		SPListItem policyRuleListItem = GetPolicyRuleListItem(policyRuleId, throwIfNull);
		if (policyRuleListItem == null)
		{
			return null;
		}
		return GetPolicyRule(policyRuleListItem);
	}

	public List<SPPolicyRule> GetPolicyRules(Guid policyDefinitionId)
	{
		return GetRulesForPolicyDefinition(policyDefinitionId);
	}

	private List<SPPolicyRule> GetRulesForPolicyDefinition(Guid policyDefinitionId)
	{
		SPListItem policyDefinitionListItem = GetPolicyDefinitionListItem(policyDefinitionId);
		if (policyDefinitionListItem == null)
		{
			return null;
		}
		SPListItemCollection lookupListItems = GetLookupListItems(PolicyRulesList, IPFieldIds.RulePolicyDefinition, policyDefinitionListItem.ID);
		if (lookupListItems != null && lookupListItems.Count > 0)
		{
			List<SPPolicyRule> list = new List<SPPolicyRule>();
			{
				foreach (SPListItem item in lookupListItems)
				{
					SPPolicyRule policyRule = GetPolicyRule(item);
					if (policyRule != null)
					{
						list.Add(policyRule);
					}
				}
				return list;
			}
		}
		return null;
	}

	public SPPolicyRule GetPolicyRule(int listItemId)
	{
		return GetPolicyRule(listItemId, null);
	}

	public SPPolicyRule GetPolicyRule(int listItemId, SPPolicyDefinition parent)
	{
		return GetPolicyRule(GetPolicyRuleListItem(listItemId, ThrowIfNull: true), parent);
	}

	public void DeletePolicyRule(Guid policyRuleId)
	{
		SPListItem policyRuleListItem = GetPolicyRuleListItem(policyRuleId, ThrowIfNull: true);
		DoAudit(policyRuleListItem, Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditObject_PolicyRule), Utility.GetResourceString(PolicyResourceManager.Ids.IP_AuditOperation_Delete), policyRuleId, string.Empty);
		try
		{
			policyRuleListItem.Delete();
		}
		catch (Exception innerException)
		{
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_ErrorDeletePolicyRule), innerException);
		}
	}

	private void FillListItem(SPListItem listItem, SPPolicyRule policyRule)
	{
		if (listItem == null)
		{
			throw new SPPerObjectPolicyException("listItem cannot be null");
		}
		if (policyRule == null)
		{
			throw new SPPerObjectPolicyException("policyRule cannot be null");
		}
		if (policyRule.Identity == Guid.Empty)
		{
			policyRule.Identity = Guid.NewGuid();
		}
		if (!policyRule.Rule.WhenChangedUtc.HasValue)
		{
			policyRule.Rule.WhenChangedUtc = DateTime.UtcNow;
		}
		policyRule.Workload = SPComplianceUtility.GetPolicyAndRuleWorkload();
		listItem[IPFieldIds.RuleId] = policyRule.Identity.ToString();
		listItem[IPFieldIds.RuleName] = policyRule.Name;
		listItem[IPFieldIds.RuleDescription] = policyRule.Description;
		listItem[IPFieldIds.RuleContent] = policyRule.RuleBlob;
		listItem[IPFieldIds.RulePolicyDefinition] = GetLookupIdByGuid(policyRule.PolicyDefinitionConfigId, PolicyDefinitionsList, IPFieldIds.PolicyDefinitionId);
		listItem[IPFieldIds.RulePriority] = policyRule.Priority;
		listItem[IPFieldIds.Scenario] = policyRule.Scenario;
		listItem[IPFieldIds.Mode] = policyRule.Mode;
		listItem[IPFieldIds.Source] = policyRule.Source;
		listItem[IPFieldIds.WorkLoad] = policyRule.Workload;
		listItem[IPFieldIds.Comment] = policyRule.Comment;
		listItem[IPFieldIds.Version] = ((Guid)policyRule.Version/*cast due to .constrained prefix*/).ToString();
		listItem[IPFieldIds.Enabled] = policyRule.Enabled;
		listItem[IPFieldIds.CreatedBy] = policyRule.CreatedBy;
		listItem[IPFieldIds.LastModifiedBy] = policyRule.LastModifiedBy;
		listItem["Created"] = policyRule.WhenCreatedUTC;
		listItem["Modified"] = policyRule.WhenChangedUTC;
	}

	private void FillFromListItem(SPListItem listItem, SPPolicyRule policyRule, SPPolicyDefinition parent = null)
	{
		if (listItem == null)
		{
			throw new SPPerObjectPolicyException("listItem cannot be null");
		}
		if (policyRule == null)
		{
			throw new SPPerObjectPolicyException("policyRule cannot be null");
		}
		policyRule.Identity = SPComplianceUtility.GetGuidFromListItem(listItem[IPFieldIds.RuleId]);
		policyRule.Name = listItem[IPFieldIds.RuleName] as string;
		policyRule.Description = listItem[IPFieldIds.RuleDescription] as string;
		policyRule.RuleBlob = listItem[IPFieldIds.RuleContent] as string;
		policyRule.PolicyDefinitionConfigId = parent?.Identity ?? GetGuidByLookupId(listItem[IPFieldIds.RulePolicyDefinition], PolicyDefinitionsList, IPFieldInternalNames.PolicyDefinitionId);
		policyRule.Priority = SPComplianceUtility.GetValueFromListItem<int>(listItem[IPFieldIds.RulePriority]);
		policyRule.Scenario = SPComplianceUtility.GetEnumValueFromListItem<PolicyScenario>(listItem[IPFieldIds.Scenario] as string);
		policyRule.Mode = SPComplianceUtility.GetEnumValueFromListItem<Mode>(listItem[IPFieldIds.Mode] as string);
		policyRule.Source = SPComplianceUtility.GetEnumValueFromListItem<PolicySource>(listItem[IPFieldIds.Source] as string);
		policyRule.Workload = SPComplianceUtility.GetEnumValueFromListItem<Workload>(listItem[IPFieldIds.WorkLoad] as string);
		policyRule.Comment = listItem[IPFieldIds.Comment] as string;
		Guid? nullableGuidFromListItem = SPComplianceUtility.GetNullableGuidFromListItem(listItem[IPFieldIds.Version]);
		policyRule.Version = (nullableGuidFromListItem.HasValue ? ((PolicyVersion)nullableGuidFromListItem.GetValueOrDefault()) : null);
		policyRule.Enabled = SPComplianceUtility.GetValueFromListItem<bool>(listItem[IPFieldIds.Enabled]);
		policyRule.CreatedBy = listItem[IPFieldIds.CreatedBy] as string;
		policyRule.LastModifiedBy = listItem[IPFieldIds.LastModifiedBy] as string;
		policyRule.WhenCreatedUTC = SPComplianceUtility.GetValueFromListItem<DateTime>(listItem["Created"]);
		policyRule.WhenChangedUTC = SPComplianceUtility.GetValueFromListItem<DateTime>(listItem["Modified"]);
		policyRule.ResetChangeTracking();
	}

	private static void Validate(SPPolicyRule policyRule)
	{
		if (policyRule.Rule == null)
		{
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_RuleEmpty));
		}
		if (policyRule.PolicyDefinitionConfigId == Guid.Empty)
		{
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_RulePolicyDefinitionIdEmpty));
		}
	}

	private SPListItem GetPolicyRuleListItem(Guid id, bool ThrowIfNull = false)
	{
		SPListItem listItem = GetListItem(PolicyRulesList, IPFieldIds.RuleId, id.ToString());
		if (ThrowIfNull && listItem == null)
		{
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_PolicyRuleNotFound, id));
		}
		return listItem;
	}

	private SPListItem GetPolicyRuleListItem(int id, bool ThrowIfNull = false)
	{
		SPListItem itemById = PolicyRulesList.GetItemById(id);
		if (ThrowIfNull && itemById == null)
		{
			throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_PolicyRuleNotFound, id));
		}
		return itemById;
	}

	private SPPolicyRule GetPolicyRule(SPListItem listItem, SPPolicyDefinition parent = null)
	{
		SPPolicyRule sPPolicyRule = new SPPolicyRule();
		FillFromListItem(listItem, sPPolicyRule, parent);
		return sPPolicyRule;
	}

	public void UpdateTenantPolicyConfig(TenantPolicyConfig tenantPolicyConfig)
	{
		if (tenantPolicyConfig == null)
		{
			throw new SPPolicyException("tenantPolicyConfig: null value");
		}
		string text = tenantPolicyConfig.ObjectToString();
		try
		{
			string text2 = policyStoreWeb.AllProperties[SPComplianceConstants.TenantPolicyConfigProperty] as string;
			policyStoreWeb.SetProperty(SPComplianceConstants.TenantPolicyConfigProperty, text);
			policyStoreWeb.Update();
			ULS.SendTraceTag(8737540u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Set Policy Config from {0} to {1} for policy store {2}", text2 ?? "(Empty)", text, policyStoreWeb.Url);
		}
		catch (Exception innerException)
		{
			throw new SPPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_ErrorUpdatePolicyConfig, text), innerException);
		}
	}

	protected override string InternalGetLocalOrganizationId()
	{
		return SPComplianceUtility.GetTenantIdAsString(policyStoreWeb.Site);
	}

	protected override T InternalNewBlankConfigInstance<T>()
	{
		if (typeof(T) == typeof(PolicyDefinitionConfig))
		{
			SPPolicyDefinition sPPolicyDefinition = CreatePolicyDefinition();
			sPPolicyDefinition.Source = ((!IsSPOOrHybrid()) ? PolicySource.Local : PolicySource.Central);
			return sPPolicyDefinition as T;
		}
		if (typeof(T) == typeof(PolicyBindingConfig))
		{
			SPPolicyBinding sPPolicyBinding = CreatePolicyBinding();
			sPPolicyBinding.Source = ((!IsSPOOrHybrid()) ? PolicySource.Local : PolicySource.Central);
			return sPPolicyBinding as T;
		}
		if (typeof(T) == typeof(PolicyAssociationConfig))
		{
			SPPolicyAssociation sPPolicyAssociation = CreatePolicyAssociation();
			sPPolicyAssociation.Source = ((!IsSPOOrHybrid()) ? PolicySource.Local : PolicySource.Central);
			return sPPolicyAssociation as T;
		}
		if (typeof(T) == typeof(PolicyRuleConfig))
		{
			SPPolicyRule sPPolicyRule = CreatePolicyRule();
			sPPolicyRule.Source = ((!IsSPOOrHybrid()) ? PolicySource.Local : PolicySource.Central);
			sPPolicyRule.RuleBlob = "<rule name=\"\" id=\"41759FF1-4991-41DD-9598-4F1ADCF485F1\"><version requiredMinVersion=\"1.0.0.0\"><condition><textQueryMatch property=\"QueryProperty\" type=\"System.String\"><value>blank</value></textQueryMatch></condition></version></rule>";
			return sPPolicyRule as T;
		}
		if (typeof(T) == typeof(PolicyBindingSetConfig))
		{
			return base.InternalNewBlankConfigInstance<T>();
		}
		throw new SPPermanentPolicyException("Invalid Type for this method");
	}

	protected override T InternalFindByIdentity<T>(Guid identity)
	{
		if (typeof(T) == typeof(PolicyDefinitionConfig))
		{
			return GetPolicyDefinition(identity, throwIfNull: false) as T;
		}
		if (typeof(T) == typeof(PolicyBindingConfig))
		{
			return GetPolicyBinding(identity, throwIfNull: false) as T;
		}
		if (typeof(T) == typeof(PolicyAssociationConfig))
		{
			return GetPolicyAssociation(identity, throwIfNull: false) as T;
		}
		if (typeof(T) == typeof(PolicyRuleConfig))
		{
			return GetPolicyRule(identity, throwIfNull: false) as T;
		}
		throw new SPPermanentPolicyException("Invalid Type for this method");
	}

	protected override IEnumerable<T> InternalFindByName<T>(string name, PolicyScenario? policyScenario = null)
	{
		if (name != "*")
		{
			throw new SPPermanentPolicyException("Wild card search other than * is not supported");
		}
		Type typeFromHandle = typeof(T);
		if (typeFromHandle == typeof(PolicyDefinitionConfig))
		{
			PolicySource source = ((!IsSPOOrHybrid()) ? PolicySource.Local : PolicySource.Central);
			if (!policyScenario.HasValue)
			{
				return GetPolicyDefinitions(source) as IEnumerable<T>;
			}
			return GetPolicyDefinitions(policyScenario.Value, source) as IEnumerable<T>;
		}
		if (typeFromHandle == typeof(PolicyAssociationConfig))
		{
			return null;
		}
		throw new SPPermanentPolicyException("Invalid Type for this method");
	}

	protected override IEnumerable<T> InternalFindByPolicyDefinitionConfigId<T>(Guid policyDefinitionConfigId)
	{
		if (typeof(T) == typeof(PolicyBindingConfig))
		{
			return GetBindingsForPolicyDefinition(policyDefinitionConfigId) as IEnumerable<T>;
		}
		if (typeof(T) == typeof(PolicyRuleConfig))
		{
			return GetRulesForPolicyDefinition(policyDefinitionConfigId) as IEnumerable<T>;
		}
		if (typeof(T) == typeof(PolicyDefinitionConfig))
		{
			List<T> list = new List<T>();
			list.Add(GetPolicyDefinition(policyDefinitionConfigId) as T);
			return list;
		}
		if (typeof(T) == typeof(PolicyBindingSetConfig))
		{
			return base.InternalFindByPolicyDefinitionConfigId<T>(policyDefinitionConfigId);
		}
		throw new SPPermanentPolicyException("Invalid Type for this method");
	}

	protected override IEnumerable<PolicyBindingConfig> InternalFindPolicyBindingConfigsByScopes(IEnumerable<string> scopes)
	{
		return GetBindingsForScopes(scopes);
	}

	protected override Dictionary<int, IEnumerable<PolicyBindingConfig>> InternalFindPolicyBindingConfigsByContainer(ComplianceItemContainer itemContainer)
	{
		return GetBindingsForContainer(itemContainer);
	}

	protected override PolicyAssociationConfig InternalFindPolicyAssociationConfigByContainer(ComplianceItemContainer itemContainer)
	{
		return GetAssociationForContainer(itemContainer);
	}

	protected override PolicyAssociationConfig InternalFindPolicyAssociationConfigByScope(string scope)
	{
		return GetAssociationForContainer(scope);
	}

	protected override void InternalSave(PolicyConfigBase instance)
	{
		if (instance == null)
		{
			throw new SPPerObjectPolicyException("instance cannot be null");
		}
		if (instance.GetType() == typeof(SPPolicyDefinition))
		{
			UpdatePolicyDefinition(instance as SPPolicyDefinition);
		}
		else if (instance.GetType() == typeof(SPPolicyBinding))
		{
			UpdatePolicyBinding(instance as SPPolicyBinding);
		}
		else if (instance.GetType() == typeof(SPPolicyAssociation))
		{
			UpdatePolicyAssociation(instance as SPPolicyAssociation);
		}
		else if (instance.GetType() == typeof(SPPolicyRule))
		{
			UpdatePolicyRule(instance as SPPolicyRule);
		}
		else if (instance.GetType() == typeof(PolicyBindingSetConfig))
		{
			base.InternalSave(instance);
		}
	}

	protected override void InternalDelete(PolicyConfigBase instance)
	{
		if (instance is SPPolicyDefinition)
		{
			DeletePolicyDefinition(instance.Identity);
		}
		else if (instance is SPPolicyBinding)
		{
			DeletePolicyBinding(instance.Identity);
		}
		else if (instance is SPPolicyAssociation)
		{
			DeletePolicyAssociation(instance.Identity);
		}
		else if (instance is SPPolicyRule)
		{
			DeletePolicyRule(instance.Identity);
		}
		else if (instance is PolicyBindingSetConfig)
		{
			base.InternalDelete(instance);
		}
	}

	protected override void InternalPublishStatus(IEnumerable<UnifiedPolicyStatus> statusUpdateNotifications)
	{
		if (!IsSPOOrHybrid())
		{
			return;
		}
		if (!SPComplianceUtility.IsUnifiedPolicySyncFlightEnabled())
		{
			ULS.SendTraceTag(4842205u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "UnifiedPolicySyncInfo: " + Utility.GetResourceString(PolicyResourceManager.Ids.IPUnifiedPolicySync_FeatureDisabled));
			return;
		}
		if (statusUpdateNotifications == null || !statusUpdateNotifications.Any())
		{
			throw new ArgumentNullException("statusUpdateNotifications", "statusUpdateNotifications mustn't be empty");
		}
		Guid? guid = SPComplianceUtility.GetMsoTenantId(policyStoreWeb.Site);
		if (!guid.HasValue)
		{
			string resourceString = Utility.GetResourceString(PolicyResourceManager.Ids.IPUnifiedPolicySync_MsoTenantIdNotFound, policyStoreWeb.Site.Url);
			ULS.SendTraceTag(4842206u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "UnifiedPolicySyncError: " + resourceString);
			guid = Guid.Empty;
		}
		foreach (UnifiedPolicyStatus statusUpdateNotification in statusUpdateNotifications)
		{
			statusUpdateNotification.TenantId = guid.Value;
		}
		TenantContext tenantContext = new TenantContext(guid.Value, policyStoreWeb.Site.Url);
		using ITenantInfoProvider tenantInfoProvider = new TenantInfoProviderFactory().CreateTenantInfoProvider(tenantContext, SPGlobal.IsSPO ? Workload.SharePoint : Workload.SharePointOnPremises);
		TenantInfo tenantInfo = tenantInfoProvider.Load();
		string syncSvcUrl = tenantInfo.SyncSvcUrl;
		string text = Guid.NewGuid().ToString();
		SPSyncAgentConfiguration policySyncConfiguration = SPComplianceUtility.GetPolicySyncConfiguration(policyStoreWeb.Site, "UnifiedPolicySyncStatusUpdateJob");
		IWorkItemQueueProvider workItemQueueProvider = PersistentWorkItemQueueProvider.CreateForNotificationEndpoint(policyStoreWeb.Site, policySyncConfiguration.MaxQueueLength, policySyncConfiguration.WorkItemExecuteDelayTime);
		SyncStatusUpdateWorkitem syncStatusUpdateWorkitem = new SyncStatusUpdateWorkitem(text, processNow: false, tenantContext, statusUpdateNotifications.ToList(), syncSvcUrl);
		workItemQueueProvider.Enqueue(syncStatusUpdateWorkitem);
		ULS.SendTraceTag(4842207u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "UnifiedPolicySyncInfo: status publish notification has been enqueued for notification " + text + ". WorkItem id is " + syncStatusUpdateWorkitem.WorkItemId);
	}

	protected override bool IsPerObjectException(Exception exception)
	{
		if (exception is SPPerObjectPolicyException)
		{
			return true;
		}
		return false;
	}

	public void NotifyUnifiedPolicySyncForWorkload(string notificationId, string syncSvcUrl, string[] changeInfos, bool syncNow, bool fullSyncForTenant, int workload)
	{
		ValidateCallerAndThrow();
		if (!SPComplianceUtility.IsUnifiedPolicySyncFlightEnabled())
		{
			string resourceString = Utility.GetResourceString(PolicyResourceManager.Ids.IPUnifiedPolicySync_FeatureDisabled);
			ULS.SendTraceTag(4798274u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "UnifiedPolicySyncError: " + resourceString);
			throw new SPException(resourceString);
		}
		if (string.IsNullOrEmpty(notificationId))
		{
			ULS.SendTraceTag(4822539u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "UnifiedPolicySyncError: notification id is not specified by the notification client");
			throw new ArgumentNullException("notificationId");
		}
		if (string.IsNullOrEmpty(syncSvcUrl))
		{
			throw new ArgumentNullException("syncSvcUrl");
		}
		if (!fullSyncForTenant && (changeInfos == null || !changeInfos.Any()))
		{
			throw new ArgumentException("changeInfos can not be null for delta sync or object sync");
		}
		if (!Enum.IsDefined(typeof(Workload), workload))
		{
			throw new ArgumentException("Workload " + workload + " is not supported!");
		}
		Workload workload2 = (Workload)workload;
		if (workload2 != Workload.SharePoint && workload2 != Workload.OneDriveForBusiness)
		{
			throw new ArgumentException("Workload " + workload + " is not supported!");
		}
		SyncWorkItem syncWorkItem = ConvertNotificationToSyncWorkItem(notificationId, syncSvcUrl, changeInfos, syncNow, fullSyncForTenant, workload2);
		try
		{
			if (syncWorkItem.Workload == Workload.OneDriveForBusiness)
			{
				List<ConfigurationObjectType> list = new List<ConfigurationObjectType>();
				foreach (ConfigurationObjectType key in syncWorkItem.WorkItemInfo.Keys)
				{
					if (key != ConfigurationObjectType.Binding && key != ConfigurationObjectType.Association)
					{
						list.Add(key);
					}
				}
				foreach (ConfigurationObjectType item in list)
				{
					syncWorkItem.WorkItemInfo.Remove(item);
				}
				if (!syncWorkItem.WorkItemInfo.Any())
				{
					ULS.SendTraceTag(6641289u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "UnifiedPolicySyncInfo: policy sync notification has been skipped for OD4B notification " + notificationId + " because there's a dupe SharePoint notification");
					return;
				}
			}
			SPSyncAgentConfiguration policySyncConfiguration = SPComplianceUtility.GetPolicySyncConfiguration(policyStoreWeb.Site, "UnifiedPolicySyncJob", calledByCsom: true);
			PersistentWorkItemQueueProvider persistentWorkItemQueueProvider = PersistentWorkItemQueueProvider.CreateForNotificationEndpoint(policyStoreWeb.Site, policySyncConfiguration.MaxQueueLength, policySyncConfiguration.WorkItemExecuteDelayTime);
			persistentWorkItemQueueProvider.Enqueue(syncWorkItem);
			ULS.SendTraceTag(4842208u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "UnifiedPolicySyncInfo: policy sync notification has been enqueued for notification " + notificationId + ". WorkItem id is " + syncWorkItem.WorkItemId);
		}
		catch (SyncAgentExceptionBase syncAgentExceptionBase)
		{
			ULS.SendTraceTag(4798275u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "UnifiedPolicySyncError: Notification {0} fails with Exception {1}: {2}", notificationId, syncAgentExceptionBase.Message, syncAgentExceptionBase.StackTrace);
			throw new SPException(syncAgentExceptionBase.Message, syncAgentExceptionBase);
		}
	}

	public void NotifyUnifiedPolicySync(string notificationId, string syncSvcUrl, string[] changeInfos, bool syncNow, bool fullSyncForTenant)
	{
		NotifyUnifiedPolicySyncForWorkload(notificationId, syncSvcUrl, changeInfos, syncNow, fullSyncForTenant, 2);
	}

	private SyncWorkItem ConvertNotificationToSyncWorkItem(string notificationId, string syncSvcUrl, string[] changeInfos, bool syncNow, bool fullSyncForTenant, Workload workload)
	{
		Guid? msoTenantId = SPComplianceUtility.GetMsoTenantId(policyStoreWeb.Site);
		if (!msoTenantId.HasValue)
		{
			string resourceString = Utility.GetResourceString(PolicyResourceManager.Ids.IPUnifiedPolicySync_MsoTenantIdNotFound, policyStoreWeb.Site.Url);
			ULS.SendTraceTag(4798276u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "UnifiedPolicySyncError: " + resourceString);
			throw new SPException(resourceString);
		}
		TenantContext tenantContext = new TenantContext(msoTenantId.Value, policyStoreWeb.Site.Url);
		List<SyncChangeInfo> list = new List<SyncChangeInfo>();
		if (changeInfos != null)
		{
			foreach (string input in changeInfos)
			{
				list.Add(new SyncChangeInfo(input));
			}
		}
		return new SyncWorkItem(notificationId, syncNow, tenantContext, list.ToArray(), syncSvcUrl, fullSyncForTenant, workload);
	}

	private bool IsSPOOrHybrid()
	{
		return Utility.IsSPOOrDlpEnableHybrid();
	}
}
