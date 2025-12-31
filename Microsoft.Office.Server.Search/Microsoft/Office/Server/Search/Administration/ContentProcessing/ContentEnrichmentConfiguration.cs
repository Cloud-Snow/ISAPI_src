using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Ceres.Evaluation.DataModel.Types;
using Microsoft.Ceres.Evaluation.Operators.Expressions;
using Microsoft.Ceres.Evaluation.Operators.Expressions.BuiltIn;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration.ContentProcessing;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ContentEnrichmentConfiguration
{
	internal const int DefaultTimeout = 5000;

	internal const int DefaultMaxRawDataSize = 5120;

	internal const int MaxTimeout = 30000;

	internal const int MinTimeout = 100;

	private const FailureMode DefaultFailureMode = FailureMode.Error;

	private const bool DefaultDebugMode = false;

	private const bool DefaultSendRawData = false;

	internal static readonly List<string> HiddenFields = new List<string> { "docaclms", "docaclsp", "docacl", "docaclmeta", "docaclgrantaccesstoall" };

	internal static readonly Dictionary<Type, List<string>> AllowedFunctions = new Dictionary<Type, List<string>>
	{
		{
			typeof(CollectionFunctions),
			new List<string> { "Count", "DictionaryCount", "Item", "ListContains" }
		},
		{
			typeof(ConversionFunctions),
			new List<string> { "ToString" }
		},
		{
			typeof(DateFunctions),
			new List<string>
			{
				"Now", "ToDate", "Quarter", "Month", "Day", "Year", "DayOfYear", "DayOfWeek", "IsInsideRange", "GetDatePart",
				"GetDateDiff", "MilliSecond", "Second", "Minute", "Hour"
			}
		},
		{
			typeof(FileFunctions),
			new List<string> { "FileName", "Extension" }
		},
		{
			typeof(GeneralFunctions),
			new List<string> { "IsNull", "IsDate", "IfThenElse" }
		},
		{
			typeof(MathFunctions),
			new List<string> { "Sqrt", "Ceiling", "Floor" }
		},
		{
			typeof(StringFunctions),
			new List<string>
			{
				"IsNullOrEmpty", "ToLower", "Length", "StartsWith", "EndsWith", "Substring", "IndexOf", "LastIndexOf", "Contains", "Trim",
				"IsMatch", "Match", "Matches", "IndexOfRegex"
			}
		}
	};

	public string Endpoint { get; set; }

	public int Timeout { get; set; }

	public FailureMode FailureMode { get; set; }

	public List<string> InputProperties { get; set; }

	public List<string> OutputProperties { get; set; }

	public string Trigger { get; set; }

	public bool DebugMode { get; set; }

	public bool SendRawData { get; set; }

	public int MaxRawDataSize { get; set; }

	internal ContentEnrichmentConfiguration(string endPoint, int timeout, FailureMode failureMode, List<string> inputProperties, List<string> outputProperties, string trigger, bool debugMode, bool sendRawData, int maxRawDataSize)
	{
		Endpoint = endPoint;
		Timeout = timeout;
		FailureMode = failureMode;
		InputProperties = inputProperties;
		OutputProperties = outputProperties;
		Trigger = trigger;
		DebugMode = debugMode;
		SendRawData = sendRawData;
		MaxRawDataSize = maxRawDataSize;
	}

	internal ContentEnrichmentConfiguration()
	{
		Timeout = 5000;
		MaxRawDataSize = 5120;
		FailureMode = FailureMode.Error;
		DebugMode = false;
		SendRawData = false;
		InputProperties = new List<string>();
		OutputProperties = new List<string>();
	}

	public bool ValidateMaxRawDataSize()
	{
		return MaxRawDataSize > 0;
	}

	internal bool ValidateTrigger(SearchServiceApplication searchServiceApplication)
	{
		SearchObjectOwner owner = new SearchObjectOwner(SearchObjectLevel.Ssa);
		ManagedPropertyInfoCollection managedProperties = searchServiceApplication.GetManagedProperties(null, 0, owner);
		RecordTypeDescriptorBuilder recordTypeDescriptorBuilder = RecordTypeDescriptors.Builder();
		recordTypeDescriptorBuilder.AddField("PropertiesBucket", BuiltInTypes.BucketType, canBeNull: true);
		Dictionary<string, ITypeDescriptor> dictionary = new Dictionary<string, ITypeDescriptor>();
		foreach (ManagedPropertyInfo item in managedProperties)
		{
			string name = item.Name;
			ITypeDescriptor evaluationType = GetEvaluationType(item);
			if (evaluationType != null)
			{
				if (Fields.IsValidFieldName(name))
				{
					recordTypeDescriptorBuilder.AddField(name, evaluationType, canBeNull: true);
				}
				else
				{
					dictionary.Add(name, evaluationType);
				}
			}
		}
		IRecordTypeDescriptor recordTypeDescriptor = recordTypeDescriptorBuilder.Build();
		int bucketIndex = recordTypeDescriptor.Position("PropertiesBucket");
		List<string> identifiers;
		try
		{
			identifiers = FunctionBinder.GetIdentifiers(Trigger, typeof(bool?), recordTypeDescriptor, dictionary, bucketIndex);
		}
		catch (Exception)
		{
			return false;
		}
		if (!FunctionBinder.ValidateExpression(Trigger, typeof(bool?), AllowedFunctions, recordTypeDescriptor, dictionary, bucketIndex))
		{
			return false;
		}
		foreach (string item2 in identifiers)
		{
			ManagedPropertyInfo managedProperty = GetManagedProperty(item2, searchServiceApplication);
			if (managedProperty == null)
			{
				return false;
			}
			if (HiddenFields.Contains(item2.ToLower()))
			{
				return false;
			}
		}
		return true;
	}

	internal bool ValidateInputProperties(SearchServiceApplication searchServiceApplication)
	{
		if (InputProperties == null || InputProperties.Count == 0)
		{
			return false;
		}
		foreach (string inputProperty in InputProperties)
		{
			if (HiddenFields.Contains(inputProperty.ToLower()))
			{
				return false;
			}
			ManagedPropertyInfo managedProperty = GetManagedProperty(inputProperty, searchServiceApplication);
			if (managedProperty == null)
			{
				return false;
			}
		}
		return true;
	}

	internal bool ValidateOutputProperties(SearchServiceApplication searchServiceApplication)
	{
		foreach (string outputProperty in OutputProperties)
		{
			if (HiddenFields.Contains(outputProperty.ToLower()))
			{
				return false;
			}
			ManagedPropertyInfo managedProperty = GetManagedProperty(outputProperty, searchServiceApplication);
			if (managedProperty == null)
			{
				return false;
			}
			if (managedProperty.IsReadOnly || managedProperty.DeleteDisallowed || managedProperty.MappingDisallowed)
			{
				return false;
			}
		}
		return true;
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
	}

	private static ITypeDescriptor GetEvaluationType(ManagedPropertyInfo property)
	{
		ITypeDescriptor typeDescriptor;
		switch (property.ManagedType)
		{
		case ManagedDataType.Integer:
			typeDescriptor = BuiltInTypes.Int32Type;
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
}
