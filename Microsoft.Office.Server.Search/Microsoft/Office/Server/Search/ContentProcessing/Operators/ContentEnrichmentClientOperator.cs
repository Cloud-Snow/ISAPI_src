using System;
using System.Collections.Generic;
using System.Globalization;
using System.ServiceModel;
using Microsoft.Ceres.Evaluation.DataModel;
using Microsoft.Ceres.Evaluation.DataModel.Types;
using Microsoft.Ceres.Evaluation.Operators;
using Microsoft.Ceres.Evaluation.Operators.Graphs;
using Microsoft.Ceres.Evaluation.Operators.PlugIns;
using Microsoft.Ceres.Evaluation.Operators.Utilities;
using Microsoft.Ceres.Evaluation.Processing;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Administration.ContentProcessing;
using Microsoft.Office.Server.Search.ContentProcessing.Util;

namespace Microsoft.Office.Server.Search.ContentProcessing.Operators;

[Operator("ContentEnrichmentClient")]
[Serializable]
public class ContentEnrichmentClientOperator : TypedOperatorBase<ContentEnrichmentClientOperator>
{
	private const int DefaultTimeout = 5000;

	private const int DefaultMaxFieldSize = 2048;

	private const int DefaultMaxRecordSize = 8196;

	private const int DefaultMaxRawDataSize = 8196;

	internal Dictionary<string, ITypeDescriptor> PropertiesInBucket { get; set; }

	[Property(Name = "overrideConfiguration")]
	public bool OverrideConfiguration { get; set; }

	[Property(Name = "managedPropertyBucket")]
	public string ManagedPropertyBucket { get; set; }

	[Property(Name = "rawDataField")]
	public string RawDataField { get; set; }

	[Property(Name = "debugMode")]
	public bool DebugMode { get; set; }

	[Property(Name = "sendRawData")]
	public bool SendRawData { get; set; }

	[Property(Name = "endpoint")]
	public string Endpoint { get; set; }

	[Property(Name = "timeout")]
	public int Timeout { get; set; }

	[Property(Name = "maxFieldSize")]
	public int MaxFieldSize { get; set; }

	[Property(Name = "maxRecordSize")]
	public int MaxRecordSize { get; set; }

	[Property(Name = "maxRawDataSize")]
	public int MaxRawDataSize { get; set; }

	[Property(Name = "Trigger")]
	public string Trigger { get; set; }

	[Property(Name = "hiddenFields")]
	public List<string> HiddenFields { get; set; }

	[Property(Name = "readOnlyFields")]
	public List<string> ReadOnlyFields { get; set; }

	[Property(Name = "failureMode")]
	public FailureMode FailureMode { get; set; }

	[Property(Name = "inputFields")]
	public List<string> InputFields { get; set; }

	[Property(Name = "outputFields")]
	public List<string> OutputFields { get; set; }

	public ContentEnrichmentClientOperator()
	{
		OverrideConfiguration = false;
		DebugMode = false;
		MaxFieldSize = 2048;
		MaxRecordSize = 8196;
		MaxRawDataSize = 8196;
		Timeout = 5000;
	}

	protected override void ValidateAndType(OperatorStatus status, IList<Edge> inputEdges)
	{
		status.SetSingleOutput(base.SingleInput.RecordSetType);
		if (OverrideConfiguration)
		{
			return;
		}
		SearchServiceApplication searchServiceApplication = GetSearchServiceApplication();
		Endpoint = searchServiceApplication.ContentProcessingEnrichmentServiceEndpoint;
		if (string.IsNullOrEmpty(Endpoint))
		{
			return;
		}
		Timeout = searchServiceApplication.ContentProcessingEnrichmentServiceTimeout;
		FailureMode = searchServiceApplication.ContentProcessingEnrichmentServiceFailureMode;
		SendRawData = searchServiceApplication.ContentProcessingEnrichmentServiceSendRawData;
		MaxRawDataSize = searchServiceApplication.ContentProcessingEnrichmentServiceMaxRawDataSize;
		if (SendRawData && !string.IsNullOrEmpty(RawDataField) && !ValidationUtils.ValidateTypedInputFieldExistence(status, RawDataField, BuiltInTypes.BlobType, inputEdges))
		{
			status.AddError("The configured field does not exist in the record schema, or does not have the correct type.", "RawDataField");
		}
		DebugMode = searchServiceApplication.ContentProcessingEnrichmentServiceDebugMode;
		if (DebugMode)
		{
			InputFields = new List<string>();
			{
				foreach (FieldOccurrence item in base.SingleInput.RecordSetType.RecordType)
				{
					ManagedPropertyInfo managedProperty = GetManagedProperty(item.Name, searchServiceApplication);
					if (managedProperty != null && !ContentEnrichmentConfiguration.HiddenFields.Contains(item.Name))
					{
						InputFields.Add(item.Name);
					}
				}
				return;
			}
		}
		Trigger = searchServiceApplication.ContentProcessingEnrichmentServiceTrigger;
		if (!string.IsNullOrEmpty(Trigger))
		{
			PropertiesInBucket = new Dictionary<string, ITypeDescriptor>();
			IRecordTypeDescriptor recordType = base.SingleInput.RecordSetType.RecordType;
			int bucketIndex = recordType.Position(ManagedPropertyBucket);
			SearchObjectOwner owner = new SearchObjectOwner(SearchObjectLevel.Ssa);
			ManagedPropertyInfoCollection managedProperties = searchServiceApplication.GetManagedProperties(null, 0, owner);
			foreach (ManagedPropertyInfo item2 in managedProperties)
			{
				string key = item2.Name;
				ITypeDescriptor evaluationType = GetEvaluationType(item2);
				if (!recordType.Contains(item2.Name))
				{
					PropertiesInBucket.Add(key, evaluationType);
				}
			}
			try
			{
				EvaluatorFunctionBinder.BindPredicate(Trigger, recordType, null, ContentEnrichmentConfiguration.AllowedFunctions, PropertiesInBucket, bucketIndex);
			}
			catch (Exception)
			{
				status.AddError("Failed to validate Trigger expression.");
			}
		}
		InputFields = searchServiceApplication.ContentProcessingEnrichmentServiceInputFields;
		OutputFields = searchServiceApplication.ContentProcessingEnrichmentServiceOutputFields;
		if ((InputFields == null || InputFields.Count == 0) && !SendRawData)
		{
			status.AddError("InputFields was empty.");
			return;
		}
		if (OutputFields != null)
		{
			foreach (string outputField in OutputFields)
			{
				ManagedPropertyInfo managedProperty2 = GetManagedProperty(outputField, searchServiceApplication);
				if (managedProperty2 == null)
				{
					string message = string.Format(CultureInfo.InvariantCulture, "The managed property {0}, which was specified as an output of the service, did not exist in the schema", new object[1] { outputField });
					status.AddError(message);
					return;
				}
			}
		}
		if (InputFields == null)
		{
			return;
		}
		foreach (string inputField in InputFields)
		{
			ManagedPropertyInfo managedProperty3 = GetManagedProperty(inputField, searchServiceApplication);
			if (managedProperty3 == null)
			{
				string message2 = string.Format(CultureInfo.InvariantCulture, "The managed property {0}, which was specified as an input of the service, did not exist in the schema", new object[1] { inputField });
				status.AddError(message2);
				break;
			}
		}
	}

	private static ManagedPropertyInfo GetManagedProperty(string name, SearchServiceApplication searchApp)
	{
		SearchObjectOwner owner = new SearchObjectOwner(SearchObjectLevel.Ssa);
		try
		{
			return searchApp.GetManagedProperty(name, owner);
		}
		catch (ObjectNotFoundException)
		{
			return null;
		}
		catch (FaultException<SearchServiceApplicationFault>)
		{
			return null;
		}
	}

	private static ITypeDescriptor GetEvaluationType(ManagedPropertyInfo property)
	{
		ITypeDescriptor typeDescriptor;
		switch (property.ManagedType)
		{
		case ManagedDataType.Integer:
			typeDescriptor = BuiltInTypes.Int64Type;
			break;
		case ManagedDataType.Binary:
			typeDescriptor = BuiltInTypes.BlobType;
			break;
		case ManagedDataType.DateTime:
			typeDescriptor = BuiltInTypes.DateTimeType;
			break;
		case ManagedDataType.Decimal:
			typeDescriptor = BuiltInTypes.DecimalType;
			break;
		case ManagedDataType.Double:
			typeDescriptor = BuiltInTypes.DoubleType;
			break;
		case ManagedDataType.Text:
			typeDescriptor = BuiltInTypes.StringType;
			break;
		case ManagedDataType.YesNo:
			typeDescriptor = BuiltInTypes.BooleanType;
			break;
		default:
			return null;
		}
		if (!property.HasMultipleValues)
		{
			return typeDescriptor;
		}
		return BuiltInTypes.ListType(typeDescriptor);
	}

	private static SearchServiceApplication GetSearchServiceApplication()
	{
		SearchServiceApplication searchServiceApplication = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetSearchServiceApplication(CtsSharePointOperatorSource.LocalNode);
		if (searchServiceApplication == null)
		{
			throw new EvaluationException("Unable to locate Search Service Application");
		}
		return searchServiceApplication;
	}
}
