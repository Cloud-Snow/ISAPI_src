using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Ceres.Evaluation.DataModel;
using Microsoft.Ceres.Evaluation.DataModel.Types;
using Microsoft.Ceres.Evaluation.DataModel.Types.BuiltIn;
using Microsoft.Ceres.Evaluation.Processing;
using Microsoft.Ceres.Evaluation.Processing.Producers;
using Microsoft.Ceres.NlpBase.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.TermStore.Operators;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.Office.Server.Search.TermStore.Processing;

internal class TermStoreLookupEvaluator : ProducerEvaluator<Microsoft.Office.Server.Search.TermStore.Operators.TermStoreLookupOperator>
{
	private sealed class TermStoreLookupProducer : SingleOutputProducer<Microsoft.Office.Server.Search.TermStore.Operators.TermStoreLookupOperator>
	{
		private static Guid DefaultRawPartitionId = MetadataWebServiceApplicationProxy.DefaultRawPartitionId;

		private static Dictionary<Guid, int> tenantsDictionaryTermCount = new Dictionary<Guid, int>();

		private int inSSAPos;

		private int inTenantPos;

		private int inTermSetPos;

		private int inParentTermPos;

		private int inLogicalDictionaryIdPos;

		private int outLabelPos;

		private int outTenantPos;

		private int outLCIDPos;

		private int outIsDefaultPos;

		private int outIsAvailableForTaggingPos;

		private int outTermPos;

		private int outCustomPropertiesPos;

		private int outLogicalDictionaryId;

		private IUpdateableRecord holder;

		private IUpdateableStringField outLabel;

		private IUpdateableGuidField outTenant;

		private IUpdateableBooleanField outIsDefault;

		private IUpdateableBooleanField outIsAvailableForTagging;

		private IUpdateableInt32Field outLCID;

		private IUpdateableGuidField outTerm;

		private IUpdateableBucketField outCustomProperties;

		private IUpdateableInt32Field outLogicalDictionary;

		private MetadataWebServiceApplicationProxy currentProxy;

		private bool currentPartitioned;

		private Guid currentSSAId;

		private int recordsProduced;

		private Guid prevTenantId;

		private int prevTermCount;

		private Guid correlationForUls = Guid.Empty;

		public TermStoreLookupProducer(Microsoft.Office.Server.Search.TermStore.Operators.TermStoreLookupOperator op)
		{
		}

		protected override void Initialize()
		{
			currentProxy = null;
			IRecordImplDescriptor recordImplDescriptor = base.OutputType.RecordType.StandardImplementation();
			holder = recordImplDescriptor.CreateUpdatableRecord();
			base.OutputProperties = new RecordSetProperties(base.OutputType, holder, recordImplDescriptor);
			inSSAPos = base.InputProperties.RecordSetType.RecordType.Position("SSA");
			inTenantPos = base.InputProperties.RecordSetType.RecordType.Position("Tenant");
			inTermSetPos = base.InputProperties.RecordSetType.RecordType.Position("TermSet");
			inParentTermPos = base.InputProperties.RecordSetType.RecordType.Position("ParentTerm");
			inLogicalDictionaryIdPos = base.InputProperties.RecordSetType.RecordType.Position("LogicalDictionary");
			outLabelPos = base.OutputType.RecordType.Position("Label");
			outTenantPos = base.OutputType.RecordType.Position("Tenant");
			outTermPos = base.OutputType.RecordType.Position("Term");
			outLCIDPos = base.OutputType.RecordType.Position("LCID");
			outIsDefaultPos = base.OutputType.RecordType.Position("isDefault");
			outIsAvailableForTaggingPos = base.OutputType.RecordType.Position("isAvailableForTagging");
			outCustomPropertiesPos = base.OutputType.RecordType.Position("CustomProperties");
			outLogicalDictionaryId = base.OutputType.RecordType.Position("LogicalDictionary");
			outLabel = (IUpdateableStringField)holder[outLabelPos];
			outTenant = (IUpdateableGuidField)holder[outTenantPos];
			outTerm = (IUpdateableGuidField)holder[outTermPos];
			outLCID = (IUpdateableInt32Field)holder[outLCIDPos];
			outIsDefault = (IUpdateableBooleanField)holder[outIsDefaultPos];
			outIsAvailableForTagging = (IUpdateableBooleanField)holder[outIsAvailableForTaggingPos];
			outCustomProperties = (IUpdateableBucketField)holder[outCustomPropertiesPos];
			outLogicalDictionary = (IUpdateableInt32Field)holder[outLogicalDictionaryId];
			if (!string.IsNullOrEmpty(base.Operator.CorrelationId) && Guid.TryParse(base.Operator.CorrelationId, out var result))
			{
				correlationForUls = result;
			}
		}

		public override void Flush()
		{
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Linguistics, ULSTraceLevel.VerboseEx))
			{
				ULS.SendTraceTag(2220130u, ULSCat.msoulscat_SEARCH_Linguistics, ULSTraceLevel.VerboseEx, ComponentName + ": Done reading termstore (Flush called): {0} records was produced", recordsProduced);
			}
			currentProxy = null;
			recordsProduced = 0;
			tenantsDictionaryTermCount.Clear();
			prevTenantId = Guid.Empty;
			prevTermCount = 0;
		}

		public override void ProcessRecord(IRecord record)
		{
			if (correlationForUls != Guid.Empty)
			{
				ULS.CorrelationStart(correlationForUls);
			}
			try
			{
				ProcessRecordInternal(record);
			}
			finally
			{
				if (correlationForUls != Guid.Empty)
				{
					ULS.CorrelationEnd();
				}
			}
		}

		private void ProcessRecordInternal(IRecord record)
		{
			Guid? guidValue = ((IGuidField)record[inSSAPos]).GuidValue;
			Guid? guidValue2 = ((IGuidField)record[inTenantPos]).GuidValue;
			Guid? guidValue3 = ((IGuidField)record[inTermSetPos]).GuidValue;
			Guid? guidValue4 = ((IGuidField)record[inParentTermPos]).GuidValue;
			int? nullableInt32Value = ((IInt32Field)record[inLogicalDictionaryIdPos]).NullableInt32Value;
			if (currentProxy == null)
			{
				if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Linguistics, ULSTraceLevel.VerboseEx))
				{
					ULS.SendTraceTag(2220131u, ULSCat.msoulscat_SEARCH_Linguistics, ULSTraceLevel.VerboseEx, ComponentName + ": Start reading termstore ssa:{0}/tenant:{1}/termset:{2}/parent:{3}/ldid:{4} use Verbose to log every next input record", guidValue, guidValue2, guidValue3, guidValue4, nullableInt32Value);
				}
				currentProxy = FindMMAProxy(guidValue.Value, base.Operator.CorrelationId, base.Operator.DictionaryName);
				currentPartitioned = currentProxy.IsPartitioned;
				currentSSAId = guidValue.Value;
			}
			else
			{
				if (!guidValue.HasValue)
				{
					HandleException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TermStoreLookupEvaluator_SsaNullInput), null, base.Operator.CorrelationId, base.Operator.DictionaryName, throwException: true);
				}
				if (guidValue.Value != currentSSAId)
				{
					HandleException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TermStoreLookupEvaluator_Format_UnexpectedSsaChange), new object[2] { guidValue, currentSSAId }), guidValue, base.Operator.CorrelationId, base.Operator.DictionaryName, throwException: true);
				}
				if (!guidValue3.HasValue)
				{
					HandleException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TermStoreLookupEvaluator_NullTermsetUnexpected), guidValue, base.Operator.CorrelationId, base.Operator.DictionaryName, throwException: true);
				}
			}
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Linguistics, ULSTraceLevel.Verbose))
			{
				ULS.SendTraceTag(2220160u, ULSCat.msoulscat_SEARCH_Linguistics, ULSTraceLevel.Verbose, ComponentName + ": Processing ssa:{0}/tenant:{1}/termset:{2}/parent:{3}/ldid:{4}", guidValue, guidValue2, guidValue3, guidValue4, nullableInt32Value);
			}
			Guid partitionId = (guidValue2.HasValue ? currentProxy.GetRawPartitionId(guidValue2.Value) : ((!currentPartitioned) ? DefaultRawPartitionId : Guid.Empty));
			List<SharedTerm> termSetWithAllTerms;
			try
			{
				termSetWithAllTerms = GetTermSetWithAllTerms(partitionId, guidValue3.Value);
			}
			catch (Exception ex)
			{
				string text = string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TermStoreLookupEvaluator_Format_UnableToRetrieveTermsFromTermstore), new object[1] { ex.Message });
				if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Linguistics, ULSTraceLevel.VerboseEx))
				{
					ULS.SendTraceTag(2220161u, ULSCat.msoulscat_SEARCH_Linguistics, ULSTraceLevel.VerboseEx, ComponentName + " : Unable to retrieve terms from TermStore. Exception:{0}", ex.ToString());
				}
				else if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Linguistics, ULSTraceLevel.Verbose))
				{
					ULS.SendTraceTag(2220162u, ULSCat.msoulscat_SEARCH_Linguistics, ULSTraceLevel.Verbose, ComponentName + " : " + text);
				}
				HandleException(text, guidValue, base.Operator.CorrelationId, base.Operator.DictionaryName, throwException: true);
				return;
			}
			if (termSetWithAllTerms == null || termSetWithAllTerms.Count == 0)
			{
				if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Linguistics, ULSTraceLevel.Medium))
				{
					ULS.SendTraceTag(2220163u, ULSCat.msoulscat_SEARCH_Linguistics, ULSTraceLevel.Medium, ComponentName + " : TermSet {0}/{1} is empty or does not exist. Skipping.", guidValue2, guidValue3);
				}
				return;
			}
			string parentInternalIdString = null;
			if (guidValue4.HasValue)
			{
				int num = FindInternalId(termSetWithAllTerms, guidValue4.Value);
				if (num < 0)
				{
					if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Linguistics, ULSTraceLevel.Medium))
					{
						ULS.SendTraceTag(2220164u, ULSCat.msoulscat_SEARCH_Linguistics, ULSTraceLevel.Medium, ComponentName + " : " + string.Format(CultureInfo.InvariantCulture, "Unable to locate Parent Term {0} inside a TermSet {1}/{2}. Skipping termset.", new object[3] { guidValue4, guidValue2, guidValue3 }));
					}
					return;
				}
				parentInternalIdString = num.ToString();
			}
			SetNextRecords(GenerateEnumerator(termSetWithAllTerms, parentInternalIdString, nullableInt32Value, guidValue));
		}

		internal List<SharedTerm> GetTermSetWithAllTerms(Guid partitionId, Guid termSetId)
		{
			DataAccessManager dam = new DataAccessManager(currentProxy, partitionId);
			if (partitionId != Guid.Empty || !currentProxy.GetIsServiceDataMapEnabled())
			{
				return dam.GetTermSetWithAllTerms(termSetId, includeDeprecated: false, limitMembership: true);
			}
			ULS.SendTraceTag(7353477u, ULSCat.msoulscat_SEARCH_Linguistics, ULSTraceLevel.Medium, "Iterating through all mapped databases to fetch all terms in term sets with ID '{1}'", termSetId);
			List<SharedTerm> terms = new List<SharedTerm>();
			SearchServiceApplication.ExecuteForEachTaxonomyDatabase(currentProxy, delegate(Guid databaseId)
			{
				List<SharedTerm> termSetWithAllTermsForDatabase = dam.GetTermSetWithAllTermsForDatabase(databaseId, termSetId, includeDeprecated: false, limitMembership: true);
				ULS.SendTraceTag(7353478u, ULSCat.msoulscat_SEARCH_Linguistics, ULSTraceLevel.Verbose, "Found {0} terms in database '{1}'", termSetWithAllTermsForDatabase.Count, databaseId);
				terms.AddRange(termSetWithAllTermsForDatabase);
				return true;
			});
			ULS.SendTraceTag(7353479u, ULSCat.msoulscat_SEARCH_Linguistics, ULSTraceLevel.Verbose, "Found {0} terms across all databases", terms.Count);
			return terms;
		}

		private IEnumerator<IRecord> GenerateEnumerator(IList<SharedTerm> sharedTerms, string parentInternalIdString, int? logicalDictionaryId, Guid? ssaId)
		{
			long totalTermLabels = 0L;
			outLogicalDictionary.NullableInt32Value = logicalDictionaryId;
			foreach (SharedTerm sharedTerm in sharedTerms)
			{
				if (parentInternalIdString != null && !IsSelfOrDescendant(parentInternalIdString, sharedTerm))
				{
					continue;
				}
				if (sharedTerm.Memberships.Count == 1)
				{
					SharedTermMembership value = sharedTerm.Memberships.First().Value;
					Dictionary<string, string> localCustomProperties = value.LocalCustomProperties;
					outCustomProperties.Clear();
					foreach (KeyValuePair<string, string> customProperty in sharedTerm.CustomProperties)
					{
						if (!localCustomProperties.ContainsKey(customProperty.Key))
						{
							outCustomProperties.AddField(customProperty.Key, StandardFields.GetStandardStringField(customProperty.Value), BuiltInTypes.StringType);
						}
					}
					foreach (KeyValuePair<string, string> item in localCustomProperties)
					{
						outCustomProperties.AddField(item.Key, StandardFields.GetStandardStringField(item.Value), BuiltInTypes.StringType);
					}
					outIsAvailableForTagging.BooleanValue = value.IsAvailableForTagging;
					outTerm.GuidValue = sharedTerm.UniqueId;
					outTenant.GuidValue = sharedTerm.PartitionId;
					bool sizeLimitReached = false;
					totalTermLabels += sharedTerm.DefaultLabels.Count + sharedTerm.NonDefaultLabels.Count;
					foreach (KeyValuePair<int, string> defLabel in sharedTerm.DefaultLabels)
					{
						if (!CheckTentantSizeLimit(sharedTerm.PartitionId, ssaId) && base.Operator.SizeLimit > 0)
						{
							sizeLimitReached = true;
							break;
						}
						IUpdateableStringField updateableStringField = outLabel;
						KeyValuePair<int, string> keyValuePair = defLabel;
						updateableStringField.StringValue = keyValuePair.Value;
						IUpdateableInt32Field updateableInt32Field = outLCID;
						KeyValuePair<int, string> keyValuePair2 = defLabel;
						updateableInt32Field.Int32Value = keyValuePair2.Key;
						outIsDefault.BooleanValue = true;
						recordsProduced++;
						yield return holder;
					}
					foreach (KeyValuePair<int, List<string>> nonDefLabelsForLanguage in sharedTerm.NonDefaultLabels)
					{
						if (sizeLimitReached)
						{
							break;
						}
						KeyValuePair<int, List<string>> keyValuePair3 = nonDefLabelsForLanguage;
						foreach (string nonDefLabel in keyValuePair3.Value)
						{
							if (base.Operator.SizeLimit > 0 && !CheckTentantSizeLimit(sharedTerm.PartitionId, ssaId))
							{
								sizeLimitReached = true;
								break;
							}
							outLabel.StringValue = nonDefLabel;
							IUpdateableInt32Field updateableInt32Field2 = outLCID;
							KeyValuePair<int, List<string>> keyValuePair4 = nonDefLabelsForLanguage;
							updateableInt32Field2.Int32Value = keyValuePair4.Key;
							outIsDefault.BooleanValue = false;
							recordsProduced++;
							yield return holder;
						}
					}
				}
				else if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Linguistics, ULSTraceLevel.Verbose))
				{
					ULS.SendTraceTag(2220165u, ULSCat.msoulscat_SEARCH_Linguistics, ULSTraceLevel.Verbose, ComponentName + " : Term {0} is ignored because it is a member of multiple termsets (not fixed yet)", sharedTerm.UniqueId);
				}
			}
			long totalTermsOutput = tenantsDictionaryTermCount.Values.Sum();
			UpdatePerformanceCounters(totalTermsOutput);
			if (correlationForUls != Guid.Empty)
			{
				ULS.CorrelationStart(correlationForUls);
			}
			ULSEvent.eventLinguisticsTermStoreLookupCompleted.Send(ULS.LogSourceName, ssaId ?? Guid.Empty, base.Operator.CorrelationId, base.Operator.DictionaryName, totalTermLabels, tenantsDictionaryTermCount.Count, totalTermsOutput);
			ULSEvent.eventLinguisticsTermStoreLookupCompletedMonitoring.Send(ULS.LogSourceName, ssaId ?? Guid.Empty, base.Operator.CorrelationId, base.Operator.DictionaryName, totalTermLabels, tenantsDictionaryTermCount.Count, totalTermsOutput);
			if (correlationForUls != Guid.Empty)
			{
				ULS.CorrelationEnd();
			}
		}

		private static bool IsSelfOrDescendant(string termInternalIdString, SharedTerm candidate)
		{
			if (candidate.Memberships.Count != 1)
			{
				return false;
			}
			string idPath = candidate.Memberships.First().Value.IdPath;
			string[] source = idPath.Split("\\".ToCharArray());
			if (source.Contains(termInternalIdString))
			{
				return true;
			}
			return false;
		}

		private static int FindInternalId(List<SharedTerm> sharedTerms, Guid termId)
		{
			foreach (SharedTerm sharedTerm in sharedTerms)
			{
				if (sharedTerm.UniqueId == termId)
				{
					return sharedTerm.Id;
				}
			}
			return -1;
		}

		private static MetadataWebServiceApplicationProxy FindMMAProxy(Guid searchServiceApplicationId, string correlationId, string dictionaryName)
		{
			SearchServiceApplication searchServiceApplication = null;
			foreach (SPServiceApplication searchApplication in SearchService.Service.SearchApplications)
			{
				searchServiceApplication = searchApplication as SearchServiceApplication;
				if (searchServiceApplication != null && searchServiceApplication.Id == searchServiceApplicationId)
				{
					break;
				}
			}
			if (searchServiceApplication == null)
			{
				HandleException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TermStoreLookupEvaluator_UnableToLocateSsa), searchServiceApplicationId, correlationId, dictionaryName, throwException: true);
			}
			SPObjectStatus managedMetaDataServiceStatus = searchServiceApplication.GetManagedMetaDataServiceStatus();
			if (managedMetaDataServiceStatus != SPObjectStatus.Online)
			{
				string text = ((managedMetaDataServiceStatus == SPObjectStatus.Disabled) ? "Managed Metadata Service has not been provisioned." : string.Format(CultureInfo.CurrentCulture, "Managed Metadata Service has a status of :{0}", new object[1] { managedMetaDataServiceStatus }));
				ULSEvent.eventLinguisticsDictionaryDeploymentFailed.Send(ULS.LogSourceName, correlationId, searchServiceApplicationId, Components.TermStoreLookup.ToString(), dictionaryName, text);
				ULSEvent.eventLinguisticsDictionaryDeploymentFailedMonitoring.Send(ULS.LogSourceName, correlationId, searchServiceApplicationId, Components.TermStoreLookup.ToString(), dictionaryName, text);
				throw new EvaluationException(text);
			}
			try
			{
				return searchServiceApplication.FindDefaultMMAProxy();
			}
			catch (InvalidOperationException ex)
			{
				string text2 = ex.ToString();
				ULSEvent.eventLinguisticsDictionaryDeploymentFailed.Send(ULS.LogSourceName, correlationId, searchServiceApplicationId, dictionaryName, Components.TermStoreLookup.ToString(), text2);
				ULSEvent.eventLinguisticsDictionaryDeploymentFailedMonitoring.Send(ULS.LogSourceName, correlationId, searchServiceApplicationId, dictionaryName, Components.TermStoreLookup.ToString(), text2);
				throw new EvaluationException(text2);
			}
		}

		private static void HandleException(string errorMessage, Guid? applicationId, string correlationId, string dictionaryName, bool throwException)
		{
			applicationId = applicationId ?? Guid.Empty;
			ULSEvent.eventLinguisticsDictionaryDeploymentFailed.Send(ULS.LogSourceName, correlationId, applicationId.Value, dictionaryName, Components.TermStoreLookup.ToString(), errorMessage);
			ULSEvent.eventLinguisticsDictionaryDeploymentFailedMonitoring.Send(ULS.LogSourceName, correlationId, applicationId.Value, dictionaryName, Components.TermStoreLookup.ToString(), errorMessage);
			if (throwException)
			{
				throw new EvaluationException(errorMessage);
			}
		}

		private bool CheckTentantSizeLimit(Guid tenantId, Guid? ssaId)
		{
			ssaId = ssaId ?? Guid.Empty;
			int value = prevTermCount;
			if (tenantId == prevTenantId || tenantsDictionaryTermCount.TryGetValue(tenantId, out value))
			{
				prevTenantId = tenantId;
				if (value >= base.Operator.SizeLimit)
				{
					if (tenantsDictionaryTermCount[tenantId] != base.Operator.SizeLimit + 1)
					{
						ULS.SendTraceTag(2393376u, ULSCat.msoulscat_SEARCH_Linguistics, ULSTraceLevel.Monitorable, "{0} : Tenant {1} has reached the maximum number of terms for dictionary {2}. Maximum number of terms allowed {3}. No more terms will be added for this tenant.", ComponentName, tenantId, base.Operator.DictionaryName, base.Operator.SizeLimit);
					}
					tenantsDictionaryTermCount[tenantId] = (prevTermCount = base.Operator.SizeLimit + 1);
					return false;
				}
				tenantsDictionaryTermCount[tenantId] = (prevTermCount = value + 1);
			}
			else
			{
				tenantsDictionaryTermCount.Add(tenantId, 1);
				prevTenantId = tenantId;
				prevTermCount = 1;
			}
			return true;
		}

		private void UpdatePerformanceCounters(long count)
		{
			switch (base.Operator.TermSetDictionaryType)
			{
			case Microsoft.Office.Server.Search.TermStore.Operators.TermStoreLookupOperator.DicionaryType.CompanyInclusionDictionary:
				ULS.PerfmonInstanceIncrement(PerformanceCounters.PerfCounterInstance, PCID.CompanyInclusionDictionaryTerms, count);
				break;
			case Microsoft.Office.Server.Search.TermStore.Operators.TermStoreLookupOperator.DicionaryType.CompanyExclusionDictionary:
				ULS.PerfmonInstanceIncrement(PerformanceCounters.PerfCounterInstance, PCID.CompanyExclusionDictionaryTerms, count);
				break;
			case Microsoft.Office.Server.Search.TermStore.Operators.TermStoreLookupOperator.DicionaryType.SpellingInclusionDictionary:
				ULS.PerfmonInstanceIncrement(PerformanceCounters.PerfCounterInstance, PCID.QuerySpellingInclusionDictionaryTerms, count);
				break;
			case Microsoft.Office.Server.Search.TermStore.Operators.TermStoreLookupOperator.DicionaryType.SpellingExclusionDictionary:
				ULS.PerfmonInstanceIncrement(PerformanceCounters.PerfCounterInstance, PCID.QuerySpellingExclusionDictionaryTerms, count);
				break;
			}
		}
	}

	private static readonly string ComponentName = typeof(Microsoft.Office.Server.Search.TermStore.Processing.TermStoreLookupEvaluator).Name;

	protected override IRecordProducer GetProducer(Microsoft.Office.Server.Search.TermStore.Operators.TermStoreLookupOperator op, IRecordSetTypeDescriptor type, IEvaluationContext context)
	{
		return new TermStoreLookupProducer(op);
	}
}
