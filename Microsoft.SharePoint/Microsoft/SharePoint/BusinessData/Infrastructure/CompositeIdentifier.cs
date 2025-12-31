using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Offlining;
using Microsoft.SharePoint.BusinessData.Runtime;

namespace Microsoft.SharePoint.BusinessData.Infrastructure;

internal class CompositeIdentifier
{
	private object[] args;

	private IEntity entity;

	private IMethod method;

	private IParameterCollection parameters;

	private Pair<ITypeDescriptor, IList<ITypeDescriptor>>[] tds;

	private AssociationInfo association;

	public bool IsForeign => association != null;

	public IEntity Entity => entity;

	internal CompositeIdentifier(Pair<ITypeDescriptor, IList<ITypeDescriptor>>[] tds, IEntity entity, IParameterCollection parameters, object[] args, IMethod method, IAssociation association)
	{
		this.tds = tds;
		this.args = args;
		this.entity = entity;
		this.method = method;
		this.parameters = parameters;
		if (association != null)
		{
			this.association = new AssociationInfo(association);
		}
	}

	public Identity GetIdentity()
	{
		uint num = 0u;
		object[] array = new object[entity.GetIdentifierCount()];
		foreach (IParameter parameter in parameters)
		{
			foreach (ITypeDescriptor item in tds[parameter.OrdinalNumber].Second)
			{
				if (((association != null && item.IsAssociationSet && association.IsSameAssociation(item.GetAssociation())) || (association == null && !item.IsAssociationSet)) && item.IsIdentifierSet && item.GetIdentifier().GetEntity().Id == entity.Id)
				{
					object obj = parameter.TypeReflector.Get(item, tds[parameter.OrdinalNumber].First, args[parameter.OrdinalNumber]);
					if (Util.AreTypesIncompatible(item, obj, parameter.TypeReflector))
					{
						throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_CompositeIdentifier_GetIdentityTypemismatch"), (obj != null) ? obj : "null", (obj != null) ? obj.GetType().FullName : Resources.ResourceManager.GetString("ApplicationRegistry_MetadataException_Unknown"), parameter.TypeReflector.GetDotNetType(item).FullName, entity.Name, entity.Namespace, parameter.GetMethod().Name, parameter.GetMethod().GetDataClass().Name, parameter.GetMethod().GetDataClass().Namespace));
					}
					array[item.GetIdentifier().OrdinalNumber] = obj;
					num++;
				}
			}
		}
		if (num != entity.GetIdentifierCount())
		{
			if (method.GetDataClass().Id == entity.Id)
			{
				throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_CompositeIdentifier_GetIdentityPK"), method.Name, method.GetDataClass().Name, method.GetDataClass().Namespace, method.GetDataClass().Name, entity.GetIdentifierCount(), num), method, "Parameters", ExceptionHelper.Instance);
			}
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_CompositeIdentifier_GetIdentityFK"), method.Name, method.GetDataClass().Name, method.GetDataClass().Namespace, entity.Name, entity.Namespace, entity.GetIdentifierCount(), num), method, "Parameters", ExceptionHelper.Instance);
		}
		try
		{
			return new Identity(array);
		}
		catch (ArgumentException innerException)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_CompositeIdentifier_NullIdentity"), entity.Name, entity.Namespace, method.Name, method.GetDataClass().Name, method.GetDataClass().Namespace), innerException);
		}
	}

	public void ClearIdentity()
	{
		SetIdentityValues(null);
	}

	public void SetIdentity(Identity id)
	{
		SetIdentityValues(id.GetIdentifierValues());
	}

	private void SetIdentityValues(object[] idValues)
	{
		uint num = 0u;
		foreach (IParameter parameter in parameters)
		{
			if (tds[parameter.OrdinalNumber].Second == null)
			{
				continue;
			}
			foreach (ITypeDescriptor item in tds[parameter.OrdinalNumber].Second)
			{
				if (((association == null || !item.IsAssociationSet || !association.IsSameAssociation(item.GetAssociation())) && (association != null || item.IsAssociationSet)) || !item.IsIdentifierSet || item.GetIdentifier().GetEntity().Id != entity.Id)
				{
					continue;
				}
				object obj = ((idValues == null) ? null : idValues[item.GetIdentifier().OrdinalNumber]);
				if (obj != null)
				{
					if (Util.AreTypesIncompatible(item, obj, parameter.TypeReflector))
					{
						bool flag = false;
						flag = FieldValueHelpers.IsTypeCsomConversionValid(obj, parameter.TypeReflector.GetDotNetType(item));
						if (flag)
						{
							obj = FieldValueHelpers.ChangeCsomDataType(obj, parameter.TypeReflector.GetDotNetType(item));
						}
						if (!flag)
						{
							throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_CompositeIdentifier_SetIdentityTypemismatch"), (obj != null) ? obj : "null", (obj != null) ? obj.GetType().FullName : Resources.ResourceManager.GetString("ApplicationRegistry_MetadataException_Unknown"), parameter.TypeReflector.GetDotNetType(item).FullName, entity.Name, entity.Namespace, parameter.GetMethod().Name, parameter.GetMethod().GetDataClass().Name, parameter.GetMethod().GetDataClass().Namespace));
						}
					}
					ITypeDescriptor first = tds[parameter.OrdinalNumber].First;
					ITypeReflector typeReflector = parameter.TypeReflector;
					if (item.Id == first.Id)
					{
						args[parameter.OrdinalNumber] = RuleInterpretingTypeReflector.SetParameterRootValue(first, obj);
					}
					else
					{
						typeReflector.Set(item, first, ref args[parameter.OrdinalNumber], obj);
					}
				}
				else
				{
					Type dotNetType = item.GetParameter().TypeReflector.GetDotNetType(item);
					if (!typeof(ValueType).IsAssignableFrom(dotNetType) || (dotNetType.IsGenericType && dotNetType.GetGenericTypeDefinition().Equals(typeof(Nullable<>))))
					{
						parameter.TypeReflector.Set(item, tds[parameter.OrdinalNumber].First, ref args[parameter.OrdinalNumber], null);
					}
					else
					{
						object primitiveDefault = DotNetTypeReflector.GetPrimitiveDefault(dotNetType);
						if (primitiveDefault == null)
						{
							parameter.TypeReflector.Set(item, tds[parameter.OrdinalNumber].First, ref args[parameter.OrdinalNumber], Activator.CreateInstance(dotNetType));
						}
						else
						{
							parameter.TypeReflector.Set(item, tds[parameter.OrdinalNumber].First, ref args[parameter.OrdinalNumber], primitiveDefault);
						}
					}
				}
				num++;
			}
		}
		if (num % entity.GetIdentifierCount() != 0 || num == 0)
		{
			if (method.GetDataClass().Id == entity.Id)
			{
				throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_CompositeIdentifier_SetIdentityPK"), method.Name, method.GetDataClass().Name, method.GetDataClass().Namespace, method.GetDataClass().Name, entity.GetIdentifierCount(), num), method, "Parameters", ExceptionHelper.Instance);
			}
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_CompositeIdentifier_SetIdentityFK"), method.Name, method.GetDataClass().Name, method.GetDataClass().Namespace, entity.Name, entity.Namespace, entity.GetIdentifierCount(), num), method, "Parameters", ExceptionHelper.Instance);
		}
	}
}
