using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Serialization;
using Microsoft.BusinessData.Infrastructure.Throttle;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.BusinessData.SystemSpecific;

namespace Microsoft.Office.Server.Search.Connector.BDC;

internal static class Util
{
	internal static void EnsureNotNull(string parameterName, object parameter)
	{
		if (parameter == null)
		{
			throw new ArgumentNullException(parameterName);
		}
	}

	internal static void EnsureNotNullOrEmpty(string parameterName, string parameter)
	{
		if (string.IsNullOrEmpty(parameter))
		{
			throw new ArgumentNullException(parameterName);
		}
	}

	internal static void Serialize<T>(T obj, Stream stream) where T : class
	{
		XmlSerializer xmlSerializer = new XmlSerializer(typeof(T));
		XmlWriter xmlWriter = XmlWriter.Create(stream);
		xmlSerializer.Serialize(xmlWriter, obj);
	}

	internal static byte[] Serialize<T>(T obj, bool compress) where T : class
	{
		MemoryStream memoryStream = new MemoryStream();
		GZipStream gZipStream = null;
		if (compress)
		{
			gZipStream = new GZipStream(memoryStream, CompressionMode.Compress);
		}
		XmlSerializer xmlSerializer = new XmlSerializer(typeof(T));
		XmlWriter xmlWriter = XmlWriter.Create(compress ? ((Stream)gZipStream) : ((Stream)memoryStream));
		xmlSerializer.Serialize(xmlWriter, obj);
		if (compress)
		{
			gZipStream.Close();
		}
		byte[] buffer = memoryStream.GetBuffer();
		memoryStream.Close();
		return buffer;
	}

	internal static T Deserialize<T>(Stream stream) where T : class
	{
		XmlSerializer xmlSerializer = new XmlSerializer(typeof(T));
		XmlReader xmlReader = XmlReader.Create(stream);
		return (T)xmlSerializer.Deserialize(xmlReader);
	}

	internal static T Deserialize<T>(byte[] buffer, bool decompress) where T : class
	{
		MemoryStream memoryStream = new MemoryStream(buffer);
		GZipStream gZipStream = null;
		if (decompress)
		{
			gZipStream = new GZipStream(memoryStream, CompressionMode.Decompress);
		}
		T result = Deserialize<T>(decompress ? ((Stream)gZipStream) : ((Stream)memoryStream));
		if (decompress)
		{
			gZipStream.Close();
		}
		memoryStream.Close();
		return result;
	}

	private static object GetPropertyValue(string propertyName, IMetadataObject metadataObject)
	{
		INamedPropertyDictionary properties = metadataObject.GetProperties();
		properties.TryGetValue(propertyName, out var value);
		return value;
	}

	internal static string GetStringProperty(string propertyName, IMetadataObject metadataObject)
	{
		string result = null;
		INamedPropertyDictionary properties = metadataObject.GetProperties();
		object value = GetPropertyValue(propertyName, metadataObject);
		if (properties.TryGetValue(propertyName, out value))
		{
			if (!(value is string))
			{
				throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.ConnectorFramework_InvalidPropertyTypeError, CultureInfo.InvariantCulture), metadataObject.GetType().Name, metadataObject.Name, value.GetType().FullName, propertyName, typeof(string).FullName));
			}
			result = (string)value;
		}
		return result;
	}

	internal static T? GetPrimitveProperty<T>(string propertyName, IMetadataObject metadataObject) where T : struct
	{
		T? result = null;
		INamedPropertyDictionary properties = metadataObject.GetProperties();
		object value = GetPropertyValue(propertyName, metadataObject);
		if (properties.TryGetValue(propertyName, out value))
		{
			if (!(value is T))
			{
				throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.ConnectorFramework_InvalidPropertyTypeError, CultureInfo.InvariantCulture), metadataObject.GetType().Name, metadataObject.Name, value.GetType().FullName, propertyName, typeof(T).FullName));
			}
			result = (T)value;
		}
		return result;
	}

	internal static T GetProperty<T>(string propertyName, IMetadataObject metadataObject) where T : class
	{
		T result = null;
		INamedPropertyDictionary properties = metadataObject.GetProperties();
		object value = GetPropertyValue(propertyName, metadataObject);
		if (properties.TryGetValue(propertyName, out value))
		{
			if (!(value is T result2))
			{
				throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.ConnectorFramework_InvalidPropertyTypeError, CultureInfo.InvariantCulture), metadataObject.GetType().Name, metadataObject.Name, value.GetType().FullName, propertyName, typeof(T).FullName));
			}
			return result2;
		}
		return result;
	}

	internal static T GetPrimitiveField<T>(string fieldName, IEntityInstance entityInstance, IMethodInstance methodInstance) where T : struct
	{
		object obj = entityInstance[fieldName];
		if (obj == null)
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.ConnectorFramework_InvalidFieldTypeError, CultureInfo.InvariantCulture), methodInstance.Name, methodInstance.GetMethod().Name, typeof(object), fieldName, typeof(T).FullName));
		}
		Type type = obj.GetType();
		if (typeof(T).IsAssignableFrom(obj.GetType()))
		{
			return (T)obj;
		}
		throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.ConnectorFramework_InvalidFieldTypeError, CultureInfo.InvariantCulture), methodInstance.Name, methodInstance.GetMethod().Name, type.FullName, fieldName, typeof(T).FullName));
	}

	internal static string GetStringField(string fieldName, IEntityInstance entityInstance, IMethodInstance methodInstance)
	{
		object obj = entityInstance[fieldName];
		if (obj == null)
		{
			return null;
		}
		Type type = obj.GetType();
		if (obj is string)
		{
			return (string)obj;
		}
		throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.ConnectorFramework_InvalidFieldTypeError, CultureInfo.InvariantCulture), methodInstance.Name, methodInstance.GetMethod().Name, type.FullName, fieldName, typeof(string).FullName));
	}

	internal static string GetIdentityAsString(IEntityInstance entityInstance)
	{
		if (entityInstance.GetIdentity() == null)
		{
			return "";
		}
		StringBuilder stringBuilder = new StringBuilder();
		bool flag = true;
		object[] identifierValues = entityInstance.GetIdentity().GetIdentifierValues();
		foreach (object obj in identifierValues)
		{
			if (flag)
			{
				flag = false;
			}
			else
			{
				stringBuilder.Append(";");
			}
			stringBuilder.Append(obj.ToString());
		}
		return stringBuilder.ToString();
	}

	internal static string ComputePath(string rootPath, string child)
	{
		return (string.IsNullOrEmpty(rootPath) ? string.Empty : (rootPath + ".")) + child;
	}

	internal static string ComputePath(string rootPath, int index)
	{
		return rootPath + "[" + index + "]";
	}

	internal static object FindFieldWithProperty(string propertyName, string path, ITypeDescriptor typeDescriptor, IEntityInstance entityInstance)
	{
		object obj = entityInstance[path];
		if (obj == null || typeDescriptor.GetProperties().ContainsKey(propertyName))
		{
			return obj;
		}
		foreach (ITypeDescriptor childTypeDescriptor in typeDescriptor.GetChildTypeDescriptors())
		{
			obj = FindFieldWithProperty(propertyName, ComputePath(path, childTypeDescriptor.Name), childTypeDescriptor, entityInstance);
			if (obj != null)
			{
				return obj;
			}
		}
		return null;
	}

	internal static bool HasProperty(string propertyName, IMetadataObject metadataObject)
	{
		EnsureNotNull("metadataObject", metadataObject);
		EnsureNotNullOrEmpty("propertyName", propertyName);
		INamedPropertyDictionary properties = metadataObject.GetProperties();
		return properties.ContainsKey(propertyName);
	}

	internal static bool IsContainer(IEntity entity)
	{
		EnsureNotNull("entity", entity);
		foreach (KeyValuePair<string, IAssociation> sourceAssociation in entity.GetSourceAssociations())
		{
			if (HasProperty("DirectoryLink", sourceAssociation.Value))
			{
				return true;
			}
		}
		return false;
	}

	internal static bool IsSmartContainer(IMethodInstance viewAccessor)
	{
		return viewAccessor.GetProperties().ContainsKey("DeletedCountField");
	}

	internal static bool HasChangeLog(IEntity entity)
	{
		IMethodInstance stereoType = GetStereoType(entity, MethodInstanceType.ChangedIdEnumerator, throwIfNotFound: false);
		IMethodInstance stereoType2 = GetStereoType(entity, MethodInstanceType.DeletedIdEnumerator, throwIfNotFound: false);
		if (stereoType != null && stereoType2 != null)
		{
			return !IsContainer(entity);
		}
		return false;
	}

	internal static IMethodInstance GetStereoType(IEntity entity, MethodInstanceType methodInstanceType, bool throwIfNotFound)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		INamedMethodInstanceDictionary methodInstances = entity.GetMethodInstances(methodInstanceType);
		if (methodInstances.Count > 0)
		{
			return methodInstances[0].Value;
		}
		if (throwIfNotFound)
		{
			switch (methodInstanceType)
			{
			case MethodInstanceType.IdEnumerator:
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.ConnectorFramework_IdEnumeratorMethodInstanceNotFound, CultureInfo.InvariantCulture), new object[1] { entity.Name }));
			case MethodInstanceType.ChangedIdEnumerator:
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.ConnectorFramework_ChangedIdEnumeratorMethodInstanceNotFound, CultureInfo.InvariantCulture), new object[1] { entity.Name }));
			case MethodInstanceType.DeletedIdEnumerator:
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.ConnectorFramework_DeletedIdEnumeratorMethodInstanceNotFound, CultureInfo.InvariantCulture), new object[1] { entity.Name }));
			case MethodInstanceType.SpecificFinder:
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.ConnectorFramework_SpecificFinderMethodInstanceNotFound, CultureInfo.InvariantCulture), new object[1] { entity.Name }));
			case MethodInstanceType.BinarySecurityDescriptorAccessor:
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.ConnectorFramework_BinarySecurityDescriptorAccessorMethodInstanceNotFound, CultureInfo.InvariantCulture), new object[1] { entity.Name }));
			case MethodInstanceType.Finder:
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.ConnectorFramework_FinderMethodInstanceNotFound, CultureInfo.InvariantCulture), new object[1] { entity.Name }));
			default:
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.ConnectorFramework_MethodInstanceNotFound, CultureInfo.InvariantCulture), new object[2]
				{
					methodInstanceType.ToString(),
					entity.Name
				}));
			}
		}
		return null;
	}

	internal static bool CompareEntity(IEntity entity1, IEntity entity2)
	{
		if (string.Equals(entity1.Name, entity2.Name, StringComparison.Ordinal))
		{
			return string.Equals(entity1.Namespace, entity2.Namespace, StringComparison.Ordinal);
		}
		return false;
	}

	internal static bool IsPrimitive(ITypeDescriptor typeDescriptor)
	{
		INamedPropertyDictionary properties = typeDescriptor.GetProperties();
		if (typeDescriptor.GetChildTypeDescriptors().Count == 0 && !properties.ContainsKey("EntityName"))
		{
			return !properties.ContainsKey("EntityNamespace");
		}
		return false;
	}

	internal static void OverrideThrottleRuleToMax(IMetadataCatalog catalog)
	{
		ILoadController loadController = catalog.GetLoadController();
		OverrideThrottleRuleToMaxInThrottleScope(loadController, ThrottleScope.Database, ThrottleType.Items);
		OverrideThrottleRuleToMaxInThrottleScope(loadController, ThrottleScope.Database, ThrottleType.Timeout);
		OverrideThrottleRuleToMaxInThrottleScope(loadController, ThrottleScope.WebService, ThrottleType.Size);
		OverrideThrottleRuleToMaxInThrottleScope(loadController, ThrottleScope.WebService, ThrottleType.Timeout);
		OverrideThrottleRuleToMaxInThrottleScope(loadController, ThrottleScope.Wcf, ThrottleType.Size);
		OverrideThrottleRuleToMaxInThrottleScope(loadController, ThrottleScope.Wcf, ThrottleType.Timeout);
		OverrideThrottleRuleToMaxInThrottleScope(loadController, ThrottleScope.Global, ThrottleType.Connections);
		OverrideThrottleRuleToMaxInThrottleScope(loadController, ThrottleScope.Custom, ThrottleType.Items);
		OverrideThrottleRuleToMaxInThrottleScope(loadController, ThrottleScope.Custom, ThrottleType.Size);
		OverrideThrottleRuleToMaxInThrottleScope(loadController, ThrottleScope.Custom, ThrottleType.Connections);
	}

	internal static void OverrideThrottleRuleToMaxInThrottleScope(ILoadController loadController, ThrottleScope throttleScope, ThrottleType throttleType)
	{
		if (loadController.IsThrottleRuleEnabled(throttleScope, throttleType))
		{
			int throttleRuleMax = loadController.GetThrottleRuleMax(throttleScope, throttleType);
			loadController.OverrideThrottleRuleDefault(throttleScope, throttleType, throttleRuleMax);
		}
	}
}
