using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Cryptography;
using System.Security.Permissions;
using System.Text;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Offlining;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal static class ModelHelper
{
	internal static ILobSystemInstance GetLobSystemInstanceFromViewAndName(IView view, string lobSystemInstanceName)
	{
		return view.Entity.GetLobSystem().GetLobSystemInstances()[lobSystemInstanceName];
	}

	internal static string GetViewGroupOfView(IView view)
	{
		string text = null;
		text = view.RelatedSpecificFinderName;
		if (string.IsNullOrEmpty(text))
		{
			text = view.Name;
		}
		return text;
	}

	internal static IView GetViewFromViewGroupName(IEntity entity, string viewGroupName)
	{
		IView view = null;
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (viewGroupName == null)
		{
			throw new ArgumentNullException("viewGroupName");
		}
		IMethodInstance methodInstance = entity.GetMethodInstances()[viewGroupName];
		if (methodInstance == null)
		{
			throw new ObjectNotFoundException();
		}
		return methodInstance.MethodInstanceType switch
		{
			MethodInstanceType.SpecificFinder => entity.GetSpecificFinderView(viewGroupName), 
			MethodInstanceType.Finder => entity.GetFinderView(viewGroupName), 
			MethodInstanceType.BulkSpecificFinder => entity.GetBulkSpecificFinderView(viewGroupName), 
			MethodInstanceType.IdEnumerator => entity.GetIdentityEnumeratorView(), 
			_ => throw new ObjectNotFoundException(), 
		};
	}

	internal static IDictionary<string, Pair<Type, object>> GetFields(IFieldValueDictionary fieldValues, IView view)
	{
		if (fieldValues == null)
		{
			throw new ArgumentNullException("fieldValues");
		}
		if (view == null)
		{
			throw new ArgumentNullException("view");
		}
		IDictionary<string, Pair<Type, object>> dictionary = null;
		if (view.Fields != null && view.Fields.Count > 0)
		{
			dictionary = new Dictionary<string, Pair<Type, object>>(view.Fields.Count);
			foreach (IField field in view.Fields)
			{
				object obj = fieldValues[field];
				if (obj == DBNull.Value)
				{
					obj = null;
				}
				ITypeReflector typeReflector = field.TypeDescriptor.GetParameter().TypeReflector;
				Type dotNetType = typeReflector.GetDotNetType(field.TypeDescriptor);
				dictionary.Add(field.Name, new Pair<Type, object>(dotNetType, obj));
			}
		}
		return dictionary;
	}

	internal static string GetVersionFieldName(IView view)
	{
		INamedPropertyDictionary properties = view.Entity.GetProperties();
		if (properties.TryGetValue("__BdcLastModifiedTimestamp", out var value))
		{
			string text = value as string;
			if (!string.IsNullOrEmpty(text) && FieldValueHelpers.VerifyDotNotation(view, text))
			{
				return text;
			}
		}
		return null;
	}

	internal static bool IsAnchorFilter(IFilterDescriptor filterDescriptor)
	{
		INamedPropertyDictionary properties = filterDescriptor.GetProperties();
		if (properties.TryGetValue("LastChangeSeen", out var value))
		{
			bool result = false;
			if (value is bool)
			{
				result = (bool)value;
			}
			return result;
		}
		return false;
	}

	internal static bool DoesCoverViewGroup(IView view)
	{
		string relatedSpecificFinderName = view.RelatedSpecificFinderName;
		if (relatedSpecificFinderName == null)
		{
			return true;
		}
		IView specificFinderView = view.Entity.GetSpecificFinderView(relatedSpecificFinderName);
		return specificFinderView.Fields.Count == view.Fields.Count;
	}

	internal static bool DoesCoverViewGroup(IView view1, IView view2)
	{
		if (IsViewInViewGroup(view1, view2))
		{
			return DoesCoverViewGroup(view1);
		}
		return false;
	}

	internal static bool IsViewInViewGroup(IView view, IView cacheView)
	{
		string relatedSpecificFinderName = view.RelatedSpecificFinderName;
		string relatedSpecificFinderName2 = cacheView.RelatedSpecificFinderName;
		if (relatedSpecificFinderName == null || relatedSpecificFinderName2 == null)
		{
			return view.Name == cacheView.Name;
		}
		IView specificFinderView = view.Entity.GetSpecificFinderView(relatedSpecificFinderName);
		IView specificFinderView2 = view.Entity.GetSpecificFinderView(relatedSpecificFinderName2);
		return specificFinderView.Fields.Count == specificFinderView2.Fields.Count;
	}

	internal static T GetMetadataObjectPropertyValueOrDefault<T>(IMetadataObject metadataObject, string propertyName)
	{
		T result = default(T);
		if (metadataObject != null && propertyName != null)
		{
			INamedPropertyDictionary properties = metadataObject.GetProperties();
			if (properties.TryGetValue(propertyName, out var value) && value is T result2)
			{
				return result2;
			}
		}
		return result;
	}

	internal static IDictionary<string, Pair<Type, object>> GetCacheFields(IFieldValueDictionary fieldValues, IList<string> offlineFields)
	{
		Dictionary<string, Pair<Type, object>> dictionary = new Dictionary<string, Pair<Type, object>>();
		foreach (string offlineField in offlineFields)
		{
			object obj = null;
			if (fieldValues.ViewDefinition.Verify(offlineField))
			{
				obj = fieldValues[offlineField];
				Type type = fieldValues.ViewDefinition.GetType(offlineField);
				dictionary.Add(offlineField, new Pair<Type, object>(type, obj));
			}
		}
		return dictionary;
	}

	internal static IList<Pair<string, UserInputFilter>> GetCacheFilters(IView view, IFilterCollection filters)
	{
		List<Pair<string, UserInputFilter>> list = new List<Pair<string, UserInputFilter>>(filters.Count);
		string relatedSpecificFinderName = view.RelatedSpecificFinderName;
		if (string.IsNullOrEmpty(relatedSpecificFinderName))
		{
			View view2 = view as View;
			IMethodInstance methodInstance = view2.MethodInstance;
			if (methodInstance.MethodInstanceType != MethodInstanceType.AssociationNavigator && methodInstance.MethodInstanceType != MethodInstanceType.Finder)
			{
				throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_ModelHelper_ViewCannotBeOfflined"));
			}
		}
		else
		{
			IMethodInstance methodInstance = view.Entity.GetMethodInstances(MethodInstanceType.SpecificFinder)[relatedSpecificFinderName];
		}
		foreach (IFilter filter in filters)
		{
			if (filter is UserInputFilter userInputFilter && (userInputFilter.FilterDescriptor.Type == FilterType.Limit || !string.IsNullOrEmpty(userInputFilter.FilterDescriptor.FilterField)))
			{
				list.Add(new Pair<string, UserInputFilter>(userInputFilter.FilterDescriptor.FilterField, userInputFilter));
			}
		}
		return list;
	}

	internal static IList<Pair<AssociationInfo, IList<Pair<IEntity, Identity>>>> GetCacheAssociations(IFieldValueDictionary entityInstance)
	{
		Dictionary<long, Pair<IAssociation, Dictionary<long, object[]>>> dictionary = new Dictionary<long, Pair<IAssociation, Dictionary<long, object[]>>>();
		foreach (IField field in entityInstance.ViewDefinition.Fields)
		{
			ITypeDescriptorCollection typeDescriptorsWithIdentifiers = TypeDescriptorRuntime.Instance.GetTypeDescriptorsWithIdentifiers(field.TypeDescriptor);
			if (typeDescriptorsWithIdentifiers.Count <= 0)
			{
				continue;
			}
			foreach (ITypeDescriptor item in typeDescriptorsWithIdentifiers)
			{
				IIdentifier identifier = item.GetIdentifier();
				if (!item.IsAssociationSet)
				{
					continue;
				}
				IAssociation association = item.GetAssociation();
				Dictionary<long, object[]> dictionary2 = null;
				if (!dictionary.TryGetValue(association.Id, out var value))
				{
					dictionary2 = new Dictionary<long, object[]>();
					IAssociationInternal associationInternal = association as IAssociationInternal;
					if (associationInternal.AssociationType == AssociationTypeEnum.ToMany)
					{
						foreach (IEntity source in association.GetSources())
						{
							dictionary2.Add(source.Id, new object[source.GetIdentifierCount()]);
						}
					}
					else
					{
						IEntity destination = association.GetDestination();
						dictionary2.Add(destination.Id, new object[destination.GetIdentifierCount()]);
					}
					dictionary.Add(association.Id, new Pair<IAssociation, Dictionary<long, object[]>>(association, dictionary2));
				}
				else
				{
					dictionary2 = value.Second;
				}
				object obj = field.TypeDescriptor.GetParameter().TypeReflector.Get(item, field.TypeDescriptor, entityInstance[field]);
				if (dictionary2.TryGetValue(item.GetIdentifier().GetEntity().Id, out var value2))
				{
					value2[identifier.OrdinalNumber] = obj;
					continue;
				}
				throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_EntityActivate_AssociationCardinalityMismatch"), item.GetAssociation().Name, item.GetAssociation().GetMethod().GetDataClass()
					.Name, item.GetAssociation().GetMethod().GetDataClass()
						.Version, item.GetAssociation().GetMethod().GetDataClass()
							.Namespace));
						}
					}
					IList<Pair<AssociationInfo, IList<Pair<IEntity, Identity>>>> list = new List<Pair<AssociationInfo, IList<Pair<IEntity, Identity>>>>();
					foreach (Pair<IAssociation, Dictionary<long, object[]>> value3 in dictionary.Values)
					{
						bool flag = false;
						List<Pair<IEntity, Identity>> list2 = new List<Pair<IEntity, Identity>>();
						IAssociationInternal associationInternal2 = value3.First as IAssociationInternal;
						if (associationInternal2.AssociationType == AssociationTypeEnum.ToMany)
						{
							foreach (IEntity source2 in value3.First.GetSources())
							{
								object[] array = value3.Second[source2.Id];
								object[] array2 = array;
								foreach (object obj2 in array2)
								{
									if (obj2 == null)
									{
										flag = true;
										break;
									}
								}
								if (!flag)
								{
									Identity t = new Identity(array);
									list2.Add(new Pair<IEntity, Identity>(source2, t));
									continue;
								}
								break;
							}
						}
						else
						{
							IEntity destination2 = value3.First.GetDestination();
							object[] array3 = value3.Second[destination2.Id];
							object[] array4 = array3;
							foreach (object obj3 in array4)
							{
								if (obj3 == null)
								{
									flag = true;
									break;
								}
							}
							if (flag)
							{
								break;
							}
							Identity t2 = new Identity(array3);
							list2.Add(new Pair<IEntity, Identity>(destination2, t2));
						}
						if (!flag)
						{
							list.Add(new Pair<AssociationInfo, IList<Pair<IEntity, Identity>>>(new AssociationInfo(value3.First), list2));
						}
					}
					return list;
				}

				internal static IList<Pair<AssociationInfo, IList<Pair<IEntity, Identity>>>> GetCacheAssociations(AssociationEntityInstancesDictionary associations)
				{
					IList<Pair<AssociationInfo, IList<Pair<IEntity, Identity>>>> list = new List<Pair<AssociationInfo, IList<Pair<IEntity, Identity>>>>();
					if (associations != null)
					{
						foreach (KeyValuePair<IAssociation, Microsoft.BusinessData.Runtime.EntityInstanceCollection> association in associations)
						{
							List<Pair<IEntity, Identity>> list2 = new List<Pair<IEntity, Identity>>();
							foreach (IEntityInstance item in association.Value)
							{
								list2.Add(new Pair<IEntity, Identity>(item.Entity, item.GetIdentity()));
							}
							list.Add(new Pair<AssociationInfo, IList<Pair<IEntity, Identity>>>(new AssociationInfo(association.Key), list2));
						}
					}
					return list;
				}

				internal static IList<Pair<IEntity, Identity>> GetEntityIdentityPair(Microsoft.BusinessData.Runtime.EntityInstanceCollection entityInstances)
				{
					List<Pair<IEntity, Identity>> list = new List<Pair<IEntity, Identity>>();
					foreach (IEntityInstance entityInstance in entityInstances)
					{
						list.Add(GetEntityIdentityPair(entityInstance));
					}
					return list;
				}

				internal static Pair<IEntity, Identity> GetEntityIdentityPair(IEntityInstance entityInstance)
				{
					return new Pair<IEntity, Identity>(entityInstance.Entity, entityInstance.GetIdentity());
				}

				internal static IList<Pair<IEntity, Identity>> GetEntityIdentityPair(IAssociatedIdSet associatedIdSet, IAssociation association)
				{
					List<Pair<IEntity, Identity>> list = new List<Pair<IEntity, Identity>>();
					foreach (IEntity source in association.GetSources())
					{
						list.Add(new Pair<IEntity, Identity>(source, associatedIdSet.GetSourceIdentity(source)));
					}
					return list;
				}

				internal static bool MethodInstanceExists(IEntity entity, MethodInstanceType methodInstanceType)
				{
					return entity.GetMethodInstances(methodInstanceType).Count != 0;
				}

				internal static bool DoesContainFKOnReturn(IView view, IAssociation association, IEntity foreignEntity)
				{
					View view2 = view as View;
					return DoesContainFKOnReturn(view2.MethodInstance, association, foreignEntity);
				}

				internal static bool DoesContainFKOnReturn(IMethodInstance methodInstance, IAssociation association, IEntity foreignEntity)
				{
					return DoesContainFKOnReturn(methodInstance, new AssociationInfo(association), foreignEntity);
				}

				internal static bool DoesContainFKOnReturn(IView view, AssociationInfo association, IEntity foreignEntity)
				{
					View view2 = view as View;
					return DoesContainFKOnReturn(view2.MethodInstance, association, foreignEntity);
				}

				internal static bool DoesContainFKOnReturn(IMethodInstance methodInstance, AssociationInfo info, IEntity foreignEntity)
				{
					List<IIdentifier> list = new List<IIdentifier>();
					list.AddRange(foreignEntity.GetIdentifiers());
					ITypeDescriptor returnTypeDescriptor = methodInstance.GetReturnTypeDescriptor();
					ITypeDescriptorCollection typeDescriptorsWithIdentifiers = TypeDescriptorRuntime.Instance.GetTypeDescriptorsWithIdentifiers(returnTypeDescriptor);
					foreach (ITypeDescriptor item in typeDescriptorsWithIdentifiers)
					{
						IIdentifier identifier = item.GetIdentifier();
						if (item.IsAssociationSet)
						{
							IAssociation association = item.GetAssociation();
							if (info.IsSameAssociation(association))
							{
								list.Remove(identifier);
							}
						}
					}
					return list.Count == 0;
				}

				internal static string FindSpecificFinderContainingFK(IEntity entityToSearch, IAssociation association, IEntity foreignEntity)
				{
					INamedMethodInstanceDictionary methodInstances = entityToSearch.GetMethodInstances(MethodInstanceType.SpecificFinder);
					foreach (IMethodInstance value in methodInstances.Values)
					{
						if (DoesContainFKOnReturn(value, association, foreignEntity))
						{
							return value.Name;
						}
					}
					return null;
				}

				internal static bool DoesAssociationDestinationHaveFK(IAssociation association)
				{
					if (association.MethodInstanceType == MethodInstanceType.Associator || association.MethodInstanceType == MethodInstanceType.Disassociator)
					{
						return false;
					}
					if (association.MethodInstanceType == MethodInstanceType.BulkAssociatedIdEnumerator)
					{
						IAssociationGroup associationGroup = association.AssociationGroup;
						if (associationGroup != null)
						{
							INamedAssociationDictionary navigators = associationGroup.GetNavigators();
							if (navigators.Count > 0)
							{
								return DoesAssociationDestinationHaveFK(navigators[0].Value);
							}
							if (associationGroup.GetAssociator() != null || associationGroup.GetDisassociator() != null)
							{
								return false;
							}
							return false;
						}
						return false;
					}
					List<IIdentifier> list = new List<IIdentifier>();
					IAssociationInternal associationInternal = association as IAssociationInternal;
					if (associationInternal.AssociationType == AssociationTypeEnum.ToOneByDestination)
					{
						return true;
					}
					foreach (IEntity source in association.GetSources())
					{
						list.AddRange(source.GetIdentifiers());
					}
					View view = new View(association);
					string relatedSpecificFinderName = view.RelatedSpecificFinderName;
					ITypeDescriptor returnTypeDescriptor;
					if (!string.IsNullOrEmpty(relatedSpecificFinderName))
					{
						IMethodInstance methodInstance = association.GetDestination().GetMethodInstance(relatedSpecificFinderName, MethodInstanceType.SpecificFinder);
						returnTypeDescriptor = methodInstance.GetReturnTypeDescriptor();
					}
					else
					{
						returnTypeDescriptor = association.GetReturnTypeDescriptor();
					}
					ITypeDescriptorCollection typeDescriptorsWithIdentifiers = TypeDescriptorRuntime.Instance.GetTypeDescriptorsWithIdentifiers(returnTypeDescriptor);
					IAssociationGroup associationGroup2 = association.AssociationGroup;
					foreach (ITypeDescriptor item in typeDescriptorsWithIdentifiers)
					{
						IIdentifier identifier = item.GetIdentifier();
						if (item.IsAssociationSet)
						{
							IAssociation association2 = item.GetAssociation();
							if (association2.Id == association.Id || (associationGroup2 != null && association2.AssociationGroup != null && association2.AssociationGroup.Id == associationGroup2.Id))
							{
								list.Remove(identifier);
							}
						}
					}
					return list.Count == 0;
				}

				internal static bool DoesStoreFK(IAssociation association, IView viewToCheck)
				{
					AssociationInfo ai = new AssociationInfo(association);
					foreach (IField field in viewToCheck.Fields)
					{
						ITypeDescriptor typeDescriptor = field.TypeDescriptor;
						if (typeDescriptor.ContainsIdentifier)
						{
							ITypeDescriptorCollection typeDescriptorsRecursive = TypeDescriptorRuntime.Instance.GetTypeDescriptorsRecursive(typeDescriptor, (ITypeDescriptor tdToCheck) => tdToCheck.IsIdentifierSet && tdToCheck.IsAssociationSet && ai.IsSameAssociation(tdToCheck.GetAssociation()));
							if (typeDescriptorsRecursive.Count > 0)
							{
								return true;
							}
						}
					}
					return false;
				}

				internal static IAssociation GetRelatedAssociation(IAssociation association, MethodInstanceType targetType)
				{
					if (association.MethodInstanceType == targetType)
					{
						return association;
					}
					IAssociationGroup associationGroup = association.AssociationGroup;
					if (associationGroup == null)
					{
						return null;
					}
					return targetType switch
					{
						MethodInstanceType.Associator => associationGroup.GetAssociator(), 
						MethodInstanceType.Disassociator => associationGroup.GetDisassociator(), 
						_ => null, 
					};
				}

				internal static HashCode GetCombinedHashCode(HashCode fieldsHash, IList<Pair<AssociationInfo, IList<Pair<IEntity, Identity>>>> associationData)
				{
					StringBuilder stringBuilder = new StringBuilder();
					stringBuilder.Append(fieldsHash.ToString());
					foreach (Pair<AssociationInfo, IList<Pair<IEntity, Identity>>> associationDatum in associationData)
					{
						stringBuilder.AppendFormat(" {0}:", associationDatum.First.StorageName.Length);
						stringBuilder.Append(associationDatum.First.StorageName);
						SortedList<string, Pair<IEntity, Identity>> sortedList = new SortedList<string, Pair<IEntity, Identity>>();
						foreach (Pair<IEntity, Identity> item in associationDatum.Second)
						{
							string key = string.Format(CultureInfo.InvariantCulture, "{0}:{1}{2}:{3}", item.First.Namespace.Length, item.First.Namespace, item.First.Name.Length, item.First.Name);
							sortedList.Add(key, item);
						}
						foreach (Pair<IEntity, Identity> value in sortedList.Values)
						{
							stringBuilder.AppendFormat("{0}:", value.First.Namespace.Length);
							stringBuilder.Append(value.First.Namespace);
							stringBuilder.AppendFormat("{0}:", value.First.Name.Length);
							stringBuilder.Append(value.First.Name);
							string text = value.Second.Serialize();
							stringBuilder.AppendFormat("{0}:", text.Length);
							stringBuilder.Append(text);
						}
					}
					HashAlgorithm hashAlgorithm = FieldValueHelpers.GetHashAlgorithm();
					return new HashCode(hashAlgorithm.ComputeHash(Encoding.Unicode.GetBytes(stringBuilder.ToString())));
				}

				internal static IList<Pair<AssociationInfo, IList<Pair<IEntity, Identity>>>> GetCacheAssociations(IMetadataCatalog catalog, IFieldValueDictionary fieldValues, IDictionary<AssociationInfo, IDictionary<IEntity, string>> associationSerializedEIRDictionary)
				{
					IList<Pair<AssociationInfo, IList<Pair<IEntity, Identity>>>> cacheAssociations = GetCacheAssociations(fieldValues);
					int num = cacheAssociations.Count;
					if (associationSerializedEIRDictionary != null)
					{
						foreach (KeyValuePair<AssociationInfo, IDictionary<IEntity, string>> item in associationSerializedEIRDictionary)
						{
							foreach (KeyValuePair<IEntity, string> item2 in item.Value)
							{
								IEntityInstance entityInstance = EntityInstanceReference.Deserialize(item2.Value, catalog).Materialize(readNow: false);
								Pair<IEntity, Identity> pair = new Pair<IEntity, Identity>(entityInstance.Entity, entityInstance.GetIdentity());
								cacheAssociations.Add(new Pair<AssociationInfo, IList<Pair<IEntity, Identity>>>(item.Key, new Pair<IEntity, Identity>[1] { pair }));
							}
							for (int i = 0; i < num; i++)
							{
								if (cacheAssociations[i].First.Association.Id == item.Key.Association.Id)
								{
									cacheAssociations.RemoveAt(i);
									num--;
									break;
								}
							}
						}
					}
					return cacheAssociations;
				}
			}
