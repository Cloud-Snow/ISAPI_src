using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Ceres.Evaluation.DataModel;
using Microsoft.Ceres.Evaluation.DataModel.Types;
using Microsoft.Ceres.NlpBase.RichTypes;
using Microsoft.Office.Server.Search.ContentProcessingEnrichment.PropertyTypes;

namespace Microsoft.Office.Server.Search.ContentProcessing.Evaluators.ContentEnrichment;

internal static class TypeConversions
{
	private static readonly Dictionary<Type, ITypeDescriptor> PrivateTypeRegistryEvaluation;

	private static readonly Dictionary<ITypeDescriptor, Type> PrivateTypeRegistryProperty;

	private static readonly Dictionary<Type, Type> PrivateTypeRegistryPropertyValue;

	static TypeConversions()
	{
		int capacity = AbstractProperty.KnownTypes().Count();
		PrivateTypeRegistryEvaluation = new Dictionary<Type, ITypeDescriptor>(capacity);
		PrivateTypeRegistryProperty = new Dictionary<ITypeDescriptor, Type>(capacity);
		PrivateTypeRegistryPropertyValue = new Dictionary<Type, Type>(capacity);
		foreach (Type item in AbstractProperty.KnownTypes())
		{
			Type type = item.GetGenericArguments()[0];
			TypeOccurrence type2 = TypeRegistry.Singleton.GetType(type);
			PrivateTypeRegistryEvaluation[item] = type2.Type;
			PrivateTypeRegistryProperty[type2.Type] = item;
			PrivateTypeRegistryPropertyValue[item] = type;
		}
	}

	internal static bool IsCompatible(ITypeDescriptor typeDescriptor, AbstractProperty property)
	{
		return PrivateTypeRegistryEvaluation[property.GetType()].Equals(typeDescriptor);
	}

	private static IUpdateableField GetEvaluationField(AbstractProperty property)
	{
		ITypeDescriptor type = PrivateTypeRegistryEvaluation[property.GetType()];
		return FieldImplRegistry.Singleton.StandardImplementation(type)?.CreateField();
	}

	internal static ITypeDescriptor GetEvaluationType(AbstractProperty property)
	{
		return PrivateTypeRegistryEvaluation[property.GetType()];
	}

	internal static Type GetPropertyType(ITypeDescriptor descriptor)
	{
		return PrivateTypeRegistryProperty[descriptor];
	}

	internal static Tuple<ITypeDescriptor, IField> PropertyToField(AbstractProperty property)
	{
		IUpdateableField evaluationField = GetEvaluationField(property);
		if (evaluationField != null)
		{
			evaluationField.Value = property.ObjectValue;
			return new Tuple<ITypeDescriptor, IField>(GetEvaluationType(property), evaluationField);
		}
		return null;
	}

	internal static AbstractProperty FieldToProperty(ITypeDescriptor typeDescriptor, IField field, string name)
	{
		if (typeDescriptor == TextualType.Singleton)
		{
			if (field is ITextualField textualField)
			{
				string value = textualField.ToString();
				Property<string> property = new Property<string>();
				property.Name = name;
				property.Value = value;
				return property;
			}
			return null;
		}
		if (!PrivateTypeRegistryProperty.ContainsKey(typeDescriptor))
		{
			return null;
		}
		Type type = PrivateTypeRegistryProperty[typeDescriptor];
		object obj = Activator.CreateInstance(type);
		if (obj is AbstractProperty abstractProperty)
		{
			abstractProperty.Name = name;
			object objectValue = field.Value;
			if (typeDescriptor.IsGenericType())
			{
				Type type2 = PrivateTypeRegistryPropertyValue[abstractProperty.GetType()];
				objectValue = Activator.CreateInstance(type2, (IEnumerable)field.Value);
			}
			abstractProperty.ObjectValue = objectValue;
			return abstractProperty;
		}
		return null;
	}
}
