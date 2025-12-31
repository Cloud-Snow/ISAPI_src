using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Ceres.ContentEngine.Util.Exceptions;
using Microsoft.Ceres.Evaluation.DataModel;
using Microsoft.Ceres.Evaluation.DataModel.Types;
using Microsoft.Ceres.Evaluation.DataModel.Types.BuiltIn;
using Microsoft.Ceres.Evaluation.Operators.Expressions;
using Microsoft.Ceres.Evaluation.Processing;
using Microsoft.Ceres.Evaluation.Processing.Producers;
using Microsoft.Office.Server.Search.Administration.ContentProcessing;
using Microsoft.Office.Server.Search.ContentProcessing.Evaluators.ContentEnrichment;
using Microsoft.Office.Server.Search.ContentProcessing.Operators;
using Microsoft.Office.Server.Search.ContentProcessingEnrichment;
using Microsoft.Office.Server.Search.ContentProcessingEnrichment.PropertyTypes;

namespace Microsoft.Office.Server.Search.ContentProcessing.Evaluators;

internal class ContentEnrichmentClientProducer : SingleOutputProducer<ContentEnrichmentClientOperator>
{
	private readonly ContentEnrichmentClientOperator op;

	private readonly IEvaluationContext context;

	private readonly IRecordSetTypeDescriptor typeDesc;

	private IUpdateableRecord holder;

	private bool isNoop;

	private bool safeToPassOnRecord;

	private Item holderItem;

	private List<AbstractProperty> itemPropertiesHolder;

	private IUpdateableBucketField managedBucketHolder;

	private Action updateActions;

	private Microsoft.Office.Server.Search.ContentProcessing.Evaluators.ContentEnrichment.Trigger trigger;

	private List<string> inputFields;

	private List<string> outputFields;

	private Microsoft.Office.Server.Search.ContentProcessing.Evaluators.ContentEnrichment.WebserviceClient client;

	private int maxFieldSizeBytes;

	private int maxItemSizeBytes;

	private int maxRawDataSizeBytes;

	private IBlobField rawDataField;

	internal ContentEnrichmentClientProducer(ContentEnrichmentClientOperator contentEnrichmentClientOperator, IRecordSetTypeDescriptor typeDescriptor, IEvaluationContext ctx)
	{
		op = contentEnrichmentClientOperator;
		typeDesc = typeDescriptor;
		context = ctx;
	}

	protected override void ReleaseManagedResources()
	{
		if (client != null)
		{
			client.Dispose();
		}
		base.ReleaseManagedResources();
	}

	protected override void Initialize()
	{
		IRecordImplDescriptor recordImplDescriptor = base.OutputType.RecordType.StandardImplementation();
		holder = recordImplDescriptor.CreateUpdatableRecord();
		base.OutputProperties = new RecordSetProperties(base.OutputType, holder, recordImplDescriptor);
		if (base.InputProperties.ReusesRecords)
		{
			safeToPassOnRecord = true;
		}
		if (string.IsNullOrEmpty(op.Endpoint))
		{
			isNoop = true;
			return;
		}
		maxFieldSizeBytes = op.MaxFieldSize * 1024;
		maxItemSizeBytes = op.MaxRecordSize * 1024;
		maxRawDataSizeBytes = op.MaxRawDataSize * 1024;
		inputFields = op.InputFields;
		outputFields = op.OutputFields;
		itemPropertiesHolder = new List<AbstractProperty>(op.InputFields.Count);
		managedBucketHolder = holder[op.ManagedPropertyBucket] as IUpdateableBucketField;
		if (op.SendRawData)
		{
			rawDataField = holder[op.RawDataField] as IBlobField;
		}
		if (!string.IsNullOrEmpty(op.Trigger))
		{
			trigger = new Microsoft.Office.Server.Search.ContentProcessing.Evaluators.ContentEnrichment.Trigger(op.Trigger, base.OutputType.RecordType, op.ManagedPropertyBucket, op.PropertiesInBucket);
			if (!trigger.ParseTrigger(context))
			{
				HandleError(3204, new ParseException());
			}
		}
		client = new Microsoft.Office.Server.Search.ContentProcessing.Evaluators.ContentEnrichment.WebserviceClient(op.Endpoint, op.Timeout, maxItemSizeBytes);
		holderItem = new Item
		{
			ItemProperties = itemPropertiesHolder
		};
	}

	private void SetSafeRecord(IRecord record)
	{
		if (safeToPassOnRecord)
		{
			SetNextRecord(record);
			return;
		}
		holder.UpdateFrom(record);
		SetNextRecord(holder);
	}

	public override void ProcessRecord(IRecord record)
	{
		if (isNoop)
		{
			SetSafeRecord(record);
			return;
		}
		if (trigger != null && !trigger.Execute(record))
		{
			SetSafeRecord(record);
			return;
		}
		holder.UpdateFrom(record);
		itemPropertiesHolder.Clear();
		holderItem.RawData = null;
		try
		{
			PopulatePayload(itemPropertiesHolder, holderItem);
		}
		catch (Exception innerException)
		{
			HandleError(3205, innerException);
			SetNextRecord(holder);
			return;
		}
		ProcessedItem item;
		try
		{
			item = client.Call(holderItem);
		}
		catch (TimeoutException innerException2)
		{
			HandleError(3201, innerException2);
			SetNextRecord(holder);
			return;
		}
		catch (Exception innerException3)
		{
			HandleError(3206, innerException3);
			SetNextRecord(holder);
			return;
		}
		if (op.DebugMode)
		{
			SetNextRecord(holder);
			return;
		}
		try
		{
			StoreResult(item);
		}
		catch (Exception innerException4)
		{
			HandleError(3208, innerException4);
			holder.UpdateFrom(record);
		}
		SetNextRecord(holder);
	}

	private void StoreResult(ProcessedItem item)
	{
		updateActions = null;
		if (item == null)
		{
			if (context.Logger.IsFinest())
			{
				context.Logger.Finest("The external ContentProcessingService returned an empty reply.");
			}
			return;
		}
		if (item.ErrorCode > 0)
		{
			HandleError(3200, null, item.ErrorCode.ToString());
			return;
		}
		if (item.ItemProperties == null)
		{
			if (context.Logger.IsFinest())
			{
				context.Logger.Finest("The external ContentProcessingService returned an empty Item.");
			}
			return;
		}
		foreach (AbstractProperty item2 in item.ItemProperties.Where((AbstractProperty prop) => prop.Name != null))
		{
			if (!outputFields.Contains(item2.Name))
			{
				HandleError(3207, null, item2.Name);
				return;
			}
			if (!SetValue(item2))
			{
				return;
			}
		}
		if (updateActions != null)
		{
			updateActions();
		}
		else if (context.Logger.IsFinest())
		{
			context.Logger.Finest("Nothing to store from the ContentProcessingService");
		}
	}

	private bool SetValue(AbstractProperty property)
	{
		int position = typeDesc.RecordType.Position(property.Name);
		if (position >= 0)
		{
			ITypeDescriptor type = typeDesc.RecordType[position].Type;
			if (!Microsoft.Office.Server.Search.ContentProcessing.Evaluators.ContentEnrichment.TypeConversions.IsCompatible(type, property))
			{
				HandleError(3203, null, property.Name, property.GetType().ToString(), Microsoft.Office.Server.Search.ContentProcessing.Evaluators.ContentEnrichment.TypeConversions.GetPropertyType(type).ToString());
				return false;
			}
			updateActions = (Action)Delegate.Combine(updateActions, (Action)delegate
			{
				holder[position].Value = property.ObjectValue;
			});
		}
		int num = managedBucketHolder.Position(property.Name);
		if (num < 0)
		{
			Tuple<ITypeDescriptor, IField> newField = Microsoft.Office.Server.Search.ContentProcessing.Evaluators.ContentEnrichment.TypeConversions.PropertyToField(property);
			if (newField != null)
			{
				updateActions = (Action)Delegate.Combine(updateActions, (Action)delegate
				{
					managedBucketHolder.AddField(property.Name, newField.Item2, newField.Item1);
				});
				return true;
			}
			return false;
		}
		IUpdateableField duplicateBucketField = managedBucketHolder[num].Duplicate();
		ITypeDescriptor bucketFieldDescriptor = managedBucketHolder.BucketValue[num].Key.Type;
		if (Microsoft.Office.Server.Search.ContentProcessing.Evaluators.ContentEnrichment.TypeConversions.IsCompatible(bucketFieldDescriptor, property))
		{
			duplicateBucketField.Value = property.ObjectValue;
			updateActions = (Action)Delegate.Combine(updateActions, (Action)delegate
			{
				managedBucketHolder.SetImmutableField(property.Name, duplicateBucketField, bucketFieldDescriptor);
			});
			return true;
		}
		HandleError(3203, null, property.Name, property.GetType().ToString(), Microsoft.Office.Server.Search.ContentProcessing.Evaluators.ContentEnrichment.TypeConversions.GetPropertyType(bucketFieldDescriptor).ToString());
		return false;
	}

	private void PopulatePayload(List<AbstractProperty> itemProperties, Item item)
	{
		long num = 0L;
		foreach (string inputField in inputFields)
		{
			int num2 = typeDesc.RecordType.Position(inputField);
			if (num2 >= 0)
			{
				IUpdateableField updateableField = holder[num2];
				if ((op.DebugMode || updateableField.SizeEstimate <= maxFieldSizeBytes) && !Fields.IsNull(updateableField))
				{
					AbstractProperty abstractProperty = Microsoft.Office.Server.Search.ContentProcessing.Evaluators.ContentEnrichment.TypeConversions.FieldToProperty(typeDesc.RecordType[num2].Type, holder[num2], inputField);
					if (abstractProperty != null)
					{
						num += updateableField.SizeEstimate;
						itemProperties.Add(abstractProperty);
					}
				}
				continue;
			}
			int num3 = managedBucketHolder.Position(inputField);
			if (num3 < 0)
			{
				continue;
			}
			IField field = managedBucketHolder[num3];
			if (!Fields.IsNull(field) && field.SizeEstimate <= maxFieldSizeBytes)
			{
				AbstractProperty abstractProperty2 = Microsoft.Office.Server.Search.ContentProcessing.Evaluators.ContentEnrichment.TypeConversions.FieldToProperty(managedBucketHolder.BucketValue[num3].Key.Type, managedBucketHolder[num3], inputField);
				if (abstractProperty2 != null)
				{
					num += field.SizeEstimate;
					itemProperties.Add(abstractProperty2);
				}
			}
		}
		if (op.DebugMode)
		{
			foreach (KeyValuePair<FieldOccurrence, IField> item2 in managedBucketHolder.BucketValue)
			{
				if (!ContentEnrichmentConfiguration.HiddenFields.Contains(item2.Key.Name) && !Fields.IsNull(item2.Value))
				{
					AbstractProperty abstractProperty3 = Microsoft.Office.Server.Search.ContentProcessing.Evaluators.ContentEnrichment.TypeConversions.FieldToProperty(item2.Key.Type, item2.Value, item2.Key.Name);
					if (abstractProperty3 != null)
					{
						itemProperties.Add(abstractProperty3);
					}
				}
			}
		}
		else if (num >= maxItemSizeBytes)
		{
			throw new ArgumentOutOfRangeException("itemProperties");
		}
		if (op.SendRawData && !Fields.IsNull(rawDataField) && rawDataField.Length() <= maxRawDataSizeBytes)
		{
			item.RawData = rawDataField.BlobValue;
		}
	}

	private void HandleError(int errorCode, Exception innerException, params string[] parameters)
	{
		Exception ex = CtsProcessingErrors.CreateError(errorCode, innerException, parameters);
		if (op.FailureMode == FailureMode.Error)
		{
			context.Logger.ErrorE("ContentProcessingEnrichmentClientEvaluator", ex);
			throw ex;
		}
		context.Logger.WarningE("ContentProcessingEnrichmentClientEvaluator", ex);
	}
}
