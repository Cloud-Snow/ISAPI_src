using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Security.Permissions;
using System.Text;
using System.Xml;
using System.Xml.Schema;
using System.Xml.Serialization;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Runtime;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal static class FieldValueHelpers
{
	internal struct DotNotationAction
	{
		private string name;

		private bool isIndexer;

		private ITypeDescriptor typeDescriptor;

		public string Name
		{
			get
			{
				return name;
			}
			set
			{
				name = value;
			}
		}

		public bool IsIndexer
		{
			get
			{
				return isIndexer;
			}
			set
			{
				isIndexer = value;
			}
		}

		public ITypeDescriptor TypeDescriptor
		{
			get
			{
				return typeDescriptor;
			}
			set
			{
				typeDescriptor = value;
			}
		}

		public override string ToString()
		{
			if (IsIndexer)
			{
				return "Index: " + Name;
			}
			return "Field: " + Name;
		}
	}

	private const string XmlSchemaNamespace = "http://www.w3.org/2001/XMLSchema";

	private const string BdcAnnotationNamespace = "http://schemas.microsoft.com/windows/2007/BusinessDataCatalog/Annotations";

	private static HashAlgorithm hashAlgorithm;

	private static IDictionary<Type, string> simpleTypes = new Dictionary<Type, string>
	{
		{
			typeof(string),
			"xs:string"
		},
		{
			typeof(sbyte),
			"xs:byte"
		},
		{
			typeof(short),
			"xs:short"
		},
		{
			typeof(int),
			"xs:int"
		},
		{
			typeof(long),
			"xs:long"
		},
		{
			typeof(byte),
			"xs:unsignedByte"
		},
		{
			typeof(ushort),
			"xs:unsignedShort"
		},
		{
			typeof(uint),
			"xs:unsignedInt"
		},
		{
			typeof(ulong),
			"xs:unsignedLong"
		},
		{
			typeof(decimal),
			""
		},
		{
			typeof(bool),
			"xs:boolean"
		},
		{
			typeof(double),
			"xs:double"
		},
		{
			typeof(float),
			"xs:float"
		},
		{
			typeof(DateTime),
			"xs:dateTime"
		},
		{
			typeof(TimeSpan),
			"xs:duration"
		},
		{
			typeof(Guid),
			""
		},
		{
			typeof(byte[]),
			"xs:base64Binary"
		},
		{
			typeof(Uri),
			"xs:anyURI"
		}
	};

	private static IDictionary<Type, List<Type>> dataTypeConversionMap = new Dictionary<Type, List<Type>>
	{
		{
			typeof(int),
			new List<Type>
			{
				typeof(short),
				typeof(long),
				typeof(byte),
				typeof(sbyte),
				typeof(ushort),
				typeof(uint),
				typeof(ulong),
				typeof(decimal),
				typeof(double),
				typeof(float)
			}
		},
		{
			typeof(double),
			new List<Type>
			{
				typeof(decimal),
				typeof(float)
			}
		},
		{
			typeof(string),
			new List<Type>
			{
				typeof(Guid),
				typeof(TimeSpan)
			}
		}
	};

	internal static bool ShouldCheckForDataConversion(Type type)
	{
		return dataTypeConversionMap.ContainsKey(type);
	}

	internal static bool IsDataTypeConversionValid(Type type, Type expectedType)
	{
		bool result = false;
		if (dataTypeConversionMap.ContainsKey(type))
		{
			expectedType = ((expectedType.IsGenericType && expectedType.GetGenericTypeDefinition().Equals(typeof(Nullable<>))) ? Nullable.GetUnderlyingType(expectedType) : expectedType);
			result = dataTypeConversionMap[type].Contains(expectedType);
		}
		return result;
	}

	internal static bool IsTypeCsomConversionValid(object value, Type expectedType)
	{
		bool result = false;
		if (value != null && SPAppAdministrationSecurityContext.CheckIfInClientRequest())
		{
			Type type = value.GetType();
			result = IsDataTypeConversionValid(type, expectedType);
		}
		return result;
	}

	internal static object ChangeCsomDataType(object value, Type expectedType)
	{
		object result = value;
		Type type = value.GetType();
		if (!expectedType.Equals(type))
		{
			if (expectedType.IsGenericType && expectedType.GetGenericTypeDefinition() == typeof(Nullable<>))
			{
				expectedType = expectedType.GetGenericArguments()[0];
			}
			if (IsDataTypeConversionValid(type, expectedType))
			{
				result = (expectedType.Equals(typeof(Guid)) ? ((object)new Guid((string)value)) : ((!expectedType.Equals(typeof(TimeSpan))) ? Convert.ChangeType(value, expectedType) : ((object)XmlConvert.ToTimeSpan((string)value))));
			}
		}
		return result;
	}

	public static string Escape(string unescaped)
	{
		return Microsoft.BusinessData.Infrastructure.Util.EscapeDotNotationPath(unescaped);
	}

	internal static List<string> GetAllFieldsDotNotation(IView view, object[] dataSources)
	{
		View view2 = view as View;
		List<string> list = new List<string>();
		if (view2.IsOfParameters)
		{
			int num = 0;
			foreach (ITypeDescriptor rootTypeDescriptor in view2.RootTypeDescriptors)
			{
				object parameterRootValue = RuleInterpretingTypeReflector.GetParameterRootValue(rootTypeDescriptor, dataSources[num++]);
				list.AddRange(GetAllFieldsDotNotation(rootTypeDescriptor, rootTypeDescriptor.GetParameter().TypeReflector, parameterRootValue, Escape(rootTypeDescriptor.Name)));
			}
		}
		else
		{
			object instance = dataSources[0];
			IEnumerator<ITypeDescriptor> enumerator2 = view2.RootTypeDescriptors.GetEnumerator();
			enumerator2.MoveNext();
			ITypeDescriptor current2 = enumerator2.Current;
			ITypeDescriptorCollection childTypeDescriptors = current2.GetChildTypeDescriptors();
			ITypeReflector typeReflector = current2.GetParameter().TypeReflector;
			foreach (ITypeDescriptor item in childTypeDescriptors)
			{
				object dataSource = typeReflector.Get(item, current2, instance);
				ITypeReflector typeReflector2 = item.GetParameter().TypeReflector;
				list.AddRange(GetAllFieldsDotNotation(item, typeReflector2, dataSource, Escape(item.Name)));
			}
		}
		return list;
	}

	internal static List<string> GetAllFieldsDotNotation(ITypeDescriptor td, ITypeReflector tr, object dataSource, string fieldDotNotation)
	{
		List<string> list = new List<string>();
		if (td.IsLeaf())
		{
			list.Add(fieldDotNotation);
		}
		else if (td.IsCollection)
		{
			list.Add(fieldDotNotation);
			IEnumerator<ITypeDescriptor> enumerator = td.GetChildTypeDescriptors().GetEnumerator();
			if (enumerator.MoveNext())
			{
				int collectionSize = tr.GetCollectionSize(td, dataSource);
				ITypeDescriptor current = enumerator.Current;
				for (int i = 0; i < collectionSize; i++)
				{
					string fieldDotNotation2 = string.Format(CultureInfo.InvariantCulture, "{0}[{1}]", new object[2] { fieldDotNotation, i });
					object dataSource2 = tr.Get(current, td, dataSource, i);
					list.AddRange(GetAllFieldsDotNotation(current, tr, dataSource2, fieldDotNotation2));
				}
			}
		}
		else
		{
			list.Add(fieldDotNotation);
			foreach (ITypeDescriptor childTypeDescriptor in td.GetChildTypeDescriptors())
			{
				StringBuilder stringBuilder = new StringBuilder(fieldDotNotation);
				stringBuilder.Append('.');
				stringBuilder.Append(Escape(childTypeDescriptor.Name));
				object dataSource3 = tr.Get(childTypeDescriptor, td, dataSource);
				list.AddRange(GetAllFieldsDotNotation(childTypeDescriptor, tr, dataSource3, stringBuilder.ToString()));
			}
		}
		return list;
	}

	public static string GetDotNotation(ITypeDescriptor root, ITypeDescriptor node)
	{
		ITypeDescriptor typeDescriptor = node;
		List<string> list = new List<string>(20);
		while (typeDescriptor.Id != root.Id)
		{
			if (typeDescriptor.IsRoot())
			{
				return null;
			}
			list.Add(typeDescriptor.Name);
			typeDescriptor = typeDescriptor.GetParentTypeDescriptor();
		}
		if (list.Count == 0)
		{
			return null;
		}
		StringBuilder stringBuilder = new StringBuilder(15 * list.Count);
		for (int num = list.Count - 1; num > 0; num--)
		{
			stringBuilder.Append(Escape(list[num]));
			stringBuilder.Append('.');
		}
		stringBuilder.Append(Escape(list[0]));
		return stringBuilder.ToString();
	}

	public static object GetValue(object adapter, ITypeDescriptor root, string dotNotation, IDictionary<string, IList<DotNotationAction>> cache)
	{
		IList<DotNotationAction> list = SplitWithTypeDescriptors(root.GetChildTypeDescriptors(), dotNotation, cache);
		ITypeDescriptor typeDescriptor = root;
		ITypeReflector typeReflector = typeDescriptor.GetParameter().TypeReflector;
		object obj = adapter;
		foreach (DotNotationAction item in list)
		{
			if (obj == null)
			{
				throw new NullReferenceException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_NullReference"), new object[2] { item.Name, dotNotation }));
			}
			obj = ((!item.IsIndexer) ? typeReflector.Get(item.TypeDescriptor, typeDescriptor, obj) : typeReflector.Get(item.TypeDescriptor, typeDescriptor, obj, int.Parse(item.Name, CultureInfo.InvariantCulture)));
			typeDescriptor = item.TypeDescriptor;
		}
		return obj;
	}

	public static void SetValue(object adapter, ITypeDescriptor root, string dotNotation, object value, IDictionary<string, IList<DotNotationAction>> cache)
	{
		SetValue(adapter, root, dotNotation, value, honorReadOnly: true, cache);
	}

	internal static void SetValue(object adapter, ITypeDescriptor root, string dotNotation, object value, bool honorReadOnly, IDictionary<string, IList<DotNotationAction>> cache)
	{
		IList<DotNotationAction> list = SplitWithTypeDescriptors(root.GetChildTypeDescriptors(), dotNotation, cache);
		ITypeDescriptor typeDescriptor = root;
		ITypeReflector typeReflector = typeDescriptor.GetParameter().TypeReflector;
		object instance = adapter;
		DotNotationAction dotNotationAction;
		for (int i = 0; i < list.Count - 1; i++)
		{
			dotNotationAction = list[i];
			if (instance == null)
			{
				throw new NullReferenceException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_NullReference"), new object[2] { dotNotationAction.Name, dotNotation }));
			}
			if (honorReadOnly && dotNotationAction.TypeDescriptor.IsReadOnly)
			{
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_ReadOnlyField"), dotNotationAction.TypeDescriptor.Id, dotNotationAction.TypeDescriptor.Name, dotNotationAction.TypeDescriptor.IsReadOnly, dotNotationAction.TypeDescriptor.ContainsReadOnly));
			}
			instance = ((!dotNotationAction.IsIndexer) ? typeReflector.Get(dotNotationAction.TypeDescriptor, typeDescriptor, instance) : typeReflector.Get(dotNotationAction.TypeDescriptor, typeDescriptor, instance, int.Parse(dotNotationAction.Name, CultureInfo.InvariantCulture)));
			typeDescriptor = dotNotationAction.TypeDescriptor;
		}
		dotNotationAction = list[list.Count - 1];
		if (instance == null)
		{
			throw new NullReferenceException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_NullReference"), new object[2] { dotNotationAction.Name, dotNotation }));
		}
		if (honorReadOnly && dotNotationAction.TypeDescriptor.ContainsReadOnly)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_ReadOnlyField"), dotNotationAction.TypeDescriptor.Id, dotNotationAction.TypeDescriptor.Name, dotNotationAction.TypeDescriptor.IsReadOnly, dotNotationAction.TypeDescriptor.ContainsReadOnly));
		}
		if (dotNotationAction.IsIndexer)
		{
			typeReflector.Set(dotNotationAction.TypeDescriptor, typeDescriptor, ref instance, value, int.Parse(dotNotationAction.Name, CultureInfo.InvariantCulture));
		}
		else
		{
			typeReflector.Set(dotNotationAction.TypeDescriptor, typeDescriptor, ref instance, value);
		}
	}

	internal static object GetValue(object[] adapters, IEnumerable<ITypeDescriptor> roots, string dotNotation, IDictionary<string, IList<DotNotationAction>> cache)
	{
		IList<DotNotationAction> list = SplitWithTypeDescriptors(roots, dotNotation, cache);
		ITypeDescriptor typeDescriptor = null;
		ITypeReflector typeReflector = null;
		object obj = null;
		foreach (DotNotationAction item in list)
		{
			if (typeDescriptor == null)
			{
				int num = 0;
				foreach (ITypeDescriptor root in roots)
				{
					if (root.Id == item.TypeDescriptor.Id)
					{
						typeDescriptor = root;
						typeReflector = typeDescriptor.GetParameter().TypeReflector;
						obj = adapters[num];
						break;
					}
					num++;
				}
			}
			else
			{
				if (obj == null)
				{
					throw new NullReferenceException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_NullReference"), new object[2] { item.Name, dotNotation }));
				}
				obj = ((!item.IsIndexer) ? typeReflector.Get(item.TypeDescriptor, typeDescriptor, obj) : typeReflector.Get(item.TypeDescriptor, typeDescriptor, obj, int.Parse(item.Name, CultureInfo.InvariantCulture)));
				typeDescriptor = item.TypeDescriptor;
			}
		}
		if (list.Count == 1)
		{
			obj = RuleInterpretingTypeReflector.GetParameterRootValue(list[0].TypeDescriptor, obj);
		}
		return obj;
	}

	internal static void InstantiatePath(object adapter, ITypeDescriptor root, string dotNotation, IMethodInstance methodInstance, bool honorReadOnly, IDictionary<string, IList<DotNotationAction>> cache)
	{
		IList<DotNotationAction> list = SplitWithTypeDescriptors(root.GetChildTypeDescriptors(), dotNotation, cache);
		ITypeDescriptor typeDescriptor = null;
		ITypeDescriptor typeDescriptor2 = root;
		ITypeReflector typeReflector = typeDescriptor2.GetParameter().TypeReflector;
		object obj = adapter;
		bool flag = false;
		object instance = null;
		object obj2 = null;
		for (int i = 0; i < list.Count; i++)
		{
			obj2 = instance;
			instance = obj;
			DotNotationAction dotNotationAction = list[i];
			if (honorReadOnly && dotNotationAction.TypeDescriptor.ContainsReadOnly)
			{
				flag = true;
			}
			if (dotNotationAction.IsIndexer)
			{
				int num = int.Parse(dotNotationAction.Name, CultureInfo.InvariantCulture);
				int collectionSize = typeReflector.GetCollectionSize(typeDescriptor2, obj);
				if (collectionSize <= num)
				{
					if (flag)
					{
						throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_ReadOnlyField"), dotNotationAction.TypeDescriptor.Id, dotNotationAction.TypeDescriptor.Name, dotNotationAction.TypeDescriptor.IsReadOnly, dotNotationAction.TypeDescriptor.ContainsReadOnly));
					}
					if (typeDescriptor != null)
					{
						object instance2 = typeReflector.Instantiate(typeDescriptor2, num + 1, methodInstance);
						if (instance2 == null)
						{
							instance2 = typeReflector.Instantiate(typeDescriptor2, num + 1);
						}
						for (int j = 0; j < collectionSize; j++)
						{
							object value = typeReflector.Get(dotNotationAction.TypeDescriptor, typeDescriptor2, obj, j);
							typeReflector.Set(dotNotationAction.TypeDescriptor, typeDescriptor2, ref instance2, value, j);
						}
						typeReflector.Set(typeDescriptor2, typeDescriptor, ref obj2, instance2);
						instance = instance2;
					}
				}
				if (i == list.Count - 1)
				{
					break;
				}
				obj = typeReflector.Get(dotNotationAction.TypeDescriptor, typeDescriptor2, instance, num);
				if (obj == null)
				{
					if (flag)
					{
						throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_ReadOnlyField"), dotNotationAction.TypeDescriptor.Id, dotNotationAction.TypeDescriptor.Name, dotNotationAction.TypeDescriptor.IsReadOnly, dotNotationAction.TypeDescriptor.ContainsReadOnly));
					}
					obj = typeReflector.Instantiate(dotNotationAction.TypeDescriptor, methodInstance);
					if (obj == null)
					{
						obj = typeReflector.Instantiate(dotNotationAction.TypeDescriptor);
					}
					typeReflector.Set(dotNotationAction.TypeDescriptor, typeDescriptor2, ref instance, obj, num);
				}
			}
			else
			{
				if (i == list.Count - 1)
				{
					break;
				}
				obj = typeReflector.Get(dotNotationAction.TypeDescriptor, typeDescriptor2, instance);
				if (obj == null)
				{
					if (flag)
					{
						throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_ReadOnlyField"), dotNotationAction.TypeDescriptor.Id, dotNotationAction.TypeDescriptor.Name, dotNotationAction.TypeDescriptor.IsReadOnly, dotNotationAction.TypeDescriptor.ContainsReadOnly));
					}
					obj = typeReflector.Instantiate(dotNotationAction.TypeDescriptor, methodInstance);
					if (obj == null)
					{
						obj = typeReflector.Instantiate(dotNotationAction.TypeDescriptor);
					}
					typeReflector.Set(dotNotationAction.TypeDescriptor, typeDescriptor2, ref instance, obj);
				}
			}
			typeDescriptor = typeDescriptor2;
			typeDescriptor2 = dotNotationAction.TypeDescriptor;
		}
	}

	internal static void SetValue(object[] adapters, IEnumerable<ITypeDescriptor> roots, string dotNotation, object value, IDictionary<string, IList<DotNotationAction>> cache)
	{
		SetValue(adapters, roots, dotNotation, value, honorReadOnly: true, cache);
	}

	internal static void SetValue(object[] adapters, IEnumerable<ITypeDescriptor> roots, string dotNotation, object value, bool honorReadOnly, IDictionary<string, IList<DotNotationAction>> cache)
	{
		IList<DotNotationAction> list = SplitWithTypeDescriptors(roots, dotNotation, cache);
		ITypeDescriptor typeDescriptor = list[0].TypeDescriptor;
		ITypeReflector typeReflector = typeDescriptor.GetParameter().TypeReflector;
		object instance = null;
		int num = 0;
		foreach (ITypeDescriptor root in roots)
		{
			if (root.Id == typeDescriptor.Id)
			{
				if (list.Count == 1)
				{
					if (honorReadOnly && list[0].TypeDescriptor.ContainsReadOnly)
					{
						throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_ReadOnlyField"), list[0].TypeDescriptor.Id, list[0].TypeDescriptor.Name, list[0].TypeDescriptor.IsReadOnly, list[0].TypeDescriptor.ContainsReadOnly));
					}
					adapters[num] = RuleInterpretingTypeReflector.SetParameterRootValue(list[0].TypeDescriptor, value);
					return;
				}
				instance = adapters[num];
				break;
			}
			num++;
		}
		DotNotationAction dotNotationAction;
		for (num = 1; num < list.Count - 1; num++)
		{
			dotNotationAction = list[num];
			if (instance == null)
			{
				throw new NullReferenceException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_NullReference"), new object[2] { dotNotationAction.Name, dotNotation }));
			}
			if (honorReadOnly && dotNotationAction.TypeDescriptor.IsReadOnly)
			{
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_ReadOnlyField"), dotNotationAction.TypeDescriptor.Id, dotNotationAction.TypeDescriptor.Name, dotNotationAction.TypeDescriptor.IsReadOnly, dotNotationAction.TypeDescriptor.ContainsReadOnly));
			}
			instance = ((!dotNotationAction.IsIndexer) ? typeReflector.Get(dotNotationAction.TypeDescriptor, typeDescriptor, instance) : typeReflector.Get(dotNotationAction.TypeDescriptor, typeDescriptor, instance, int.Parse(dotNotationAction.Name, CultureInfo.InvariantCulture)));
			typeDescriptor = dotNotationAction.TypeDescriptor;
		}
		dotNotationAction = list[list.Count - 1];
		if (instance == null)
		{
			throw new NullReferenceException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_NullReference"), new object[2] { dotNotationAction.Name, dotNotation }));
		}
		if (honorReadOnly && dotNotationAction.TypeDescriptor.ContainsReadOnly)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_ReadOnlyField"), dotNotationAction.TypeDescriptor.Id, dotNotationAction.TypeDescriptor.Name, dotNotationAction.TypeDescriptor.IsReadOnly, dotNotationAction.TypeDescriptor.ContainsReadOnly));
		}
		if (dotNotationAction.IsIndexer)
		{
			typeReflector.Set(dotNotationAction.TypeDescriptor, typeDescriptor, ref instance, value, int.Parse(dotNotationAction.Name, CultureInfo.InvariantCulture));
		}
		else
		{
			typeReflector.Set(dotNotationAction.TypeDescriptor, typeDescriptor, ref instance, value);
		}
	}

	internal static bool VerifyDotNotation(IView view, string dotNotation)
	{
		return VerifyDotNotation(view, dotNotation, null);
	}

	internal static bool VerifyDotNotation(IView view, string dotNotation, IDictionary<string, IList<DotNotationAction>> cache)
	{
		IList<ITypeDescriptor> list = new List<ITypeDescriptor>(view.Fields.Count);
		foreach (IField field in view.Fields)
		{
			list.Add(field.TypeDescriptor);
		}
		return SplitWithTypeDescriptors(list, dotNotation, cache, throwWhenAbsent: false) != null;
	}

	internal static ITypeDescriptor GetTypeDescriptorByDotNotation(IView view, string dotNotation)
	{
		return GetTypeDescriptorByDotNotation(view, dotNotation, null);
	}

	internal static ITypeDescriptor GetTypeDescriptorByDotNotation(IView view, string dotNotation, IDictionary<string, IList<DotNotationAction>> cache)
	{
		View view2 = view as View;
		IEnumerable<ITypeDescriptor> roots;
		if (view2.IsOfParameters)
		{
			roots = view2.RootTypeDescriptors;
		}
		else
		{
			IEnumerator<ITypeDescriptor> enumerator = view2.RootTypeDescriptors.GetEnumerator();
			enumerator.MoveNext();
			roots = enumerator.Current.GetChildTypeDescriptors();
		}
		IList<DotNotationAction> list = SplitWithTypeDescriptors(roots, dotNotation, cache);
		return list[list.Count - 1].TypeDescriptor;
	}

	internal static ITypeDescriptor GetTypeDescriptorByDotNotation(ITypeDescriptor root, string dotNotation, IDictionary<string, IList<DotNotationAction>> cache)
	{
		IEnumerable<ITypeDescriptor> roots = new ITypeDescriptor[1] { root };
		IList<DotNotationAction> list = SplitWithTypeDescriptors(roots, dotNotation, cache);
		return list[list.Count - 1].TypeDescriptor;
	}

	internal static Type GetTypeByDotNotation(IView view, string dotNotation)
	{
		return GetTypeByDotNotation(view, dotNotation, null);
	}

	internal static Type GetTypeByDotNotation(IView view, string dotNotation, IDictionary<string, IList<DotNotationAction>> cache)
	{
		ITypeDescriptor typeDescriptorByDotNotation = GetTypeDescriptorByDotNotation(view, dotNotation, cache);
		return typeDescriptorByDotNotation.GetParameter().TypeReflector.GetDotNetType(typeDescriptorByDotNotation);
	}

	internal static IList<DotNotationAction> SplitWithTypeDescriptors(IEnumerable<ITypeDescriptor> roots, string dotNotation, IDictionary<string, IList<DotNotationAction>> cache)
	{
		return SplitWithTypeDescriptors(roots, dotNotation, cache, throwWhenAbsent: true);
	}

	internal static IList<DotNotationAction> SplitWithTypeDescriptors(IEnumerable<ITypeDescriptor> roots, string dotNotation, IDictionary<string, IList<DotNotationAction>> cache, bool throwWhenAbsent)
	{
		IList<DotNotationAction> value = null;
		bool flag = false;
		if (cache != null && cache.TryGetValue(dotNotation, out value))
		{
			flag = true;
		}
		if (!flag)
		{
			value = SplitWithTypeDescriptorsInternal(roots, dotNotation);
			if (cache != null)
			{
				cache[dotNotation] = value;
			}
		}
		if (value == null && throwWhenAbsent)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_TypeDescriptorMismatch"), new object[1] { dotNotation }));
		}
		return value;
	}

	private static IList<DotNotationAction> SplitWithTypeDescriptorsInternal(IEnumerable<ITypeDescriptor> roots, string dotNotation)
	{
		IEnumerable<ITypeDescriptor> enumerable = roots;
		IList<DotNotationAction> list = Split(dotNotation);
		for (int i = 0; i < list.Count; i++)
		{
			DotNotationAction value = list[i];
			bool flag = false;
			foreach (ITypeDescriptor item in enumerable)
			{
				if (value.IsIndexer)
				{
					ITypeDescriptor parentTypeDescriptor = item.GetParentTypeDescriptor();
					if (!parentTypeDescriptor.IsCollection || parentTypeDescriptor.GetChildTypeDescriptors().Count != 1)
					{
						throw new InvalidMetadataObjectException("Type descriptor should have been a collection with a single child");
					}
					flag = true;
				}
				else if (item.Name == value.Name)
				{
					flag = true;
				}
				if (flag)
				{
					enumerable = item.GetChildTypeDescriptors();
					value.TypeDescriptor = item;
					list[i] = value;
					break;
				}
			}
			if (!flag)
			{
				return null;
			}
		}
		return list;
	}

	internal static IList<DotNotationAction> Split(string dotNotation)
	{
		if (string.IsNullOrEmpty(dotNotation))
		{
			throw new ArgumentNullException(dotNotation);
		}
		List<DotNotationAction> list = new List<DotNotationAction>(20);
		DotNotationAction item = default(DotNotationAction);
		char[] array = new char[dotNotation.Length];
		bool flag = false;
		int num = 0;
		bool flag2 = false;
		bool flag3 = false;
		for (int i = 0; i < dotNotation.Length; i++)
		{
			char c = dotNotation[i];
			bool flag4 = false;
			if (flag)
			{
				if (c != '.' && c != '\\' && c != '[')
				{
					throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_InvalidEscapeChar"), new object[3] { dotNotation, c, i }));
				}
				array[num++] = c;
				flag = false;
			}
			else if (c == '\\')
			{
				if (flag3)
				{
					throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_IndexerInvalidFollow"), new object[3] { dotNotation, c, i }));
				}
				flag = true;
			}
			else if (!flag2 && c == '[')
			{
				if (i == 0)
				{
					item.IsIndexer = true;
				}
				else
				{
					flag4 = true;
				}
				flag2 = true;
			}
			else if (!flag2 && c == '.')
			{
				flag4 = true;
			}
			else if (flag2 && c == ']')
			{
				flag2 = false;
				flag3 = true;
			}
			else
			{
				if (flag3)
				{
					throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_InvalidEscapeChar"), new object[3] { dotNotation, c, i }));
				}
				if (flag2 && !char.IsDigit(c))
				{
					throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_CharacterInIndexer"), new object[3] { dotNotation, c, i }));
				}
				array[num++] = c;
			}
			if (flag4)
			{
				if (num == 0)
				{
					throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_ZeroLengthToken"), new object[2] { dotNotation, i }));
				}
				item.Name = new string(array, 0, num);
				list.Add(item);
				if ((long)list.Count > 20L)
				{
					throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_TooDeep"), new object[2] { 20u, dotNotation }));
				}
				item = default(DotNotationAction);
				if (flag2)
				{
					item.IsIndexer = true;
				}
				num = 0;
				flag3 = false;
			}
		}
		if (flag)
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_InvalidEnd"), new object[2] { dotNotation, '\\' }));
		}
		if (num == 0)
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_InvalidEnd"), new object[2] { dotNotation, '.' }));
		}
		item.Name = new string(array, 0, num);
		list.Add(item);
		if ((long)list.Count > 20L)
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_TooDeep"), new object[2] { 20u, dotNotation }));
		}
		if (flag2)
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_DotNotation_InvalidEnd"), new object[2] { dotNotation, '[' }));
		}
		return list;
	}

	private static string GetXmlNamespaceFromTypeDescriptor(ITypeDescriptor td)
	{
		string text = td.GetParameter().GetMethod().GetDataClass()
			.Namespace;
		return Uri.EscapeUriString("http://tempuri.org/XMLSchema.xsd/" + text);
	}

	private static string GetXmlNamespaceFromView(IView view)
	{
		string text = view.Entity.Namespace;
		return Uri.EscapeUriString("http://tempuri.org/XMLSchema.xsd/" + text);
	}

	public static string GenerateSchema(ITypeDescriptor td)
	{
		return GenerateSchema(td.GetChildTypeDescriptors(), td.Name, GetXmlNamespaceFromTypeDescriptor(td), null);
	}

	public static string GenerateSchema(IView view)
	{
		View view2 = view as View;
		if (view2.IsOfParameters)
		{
			return GenerateSchema(view2.RootTypeDescriptors, view);
		}
		IEnumerator<ITypeDescriptor> enumerator = view2.RootTypeDescriptors.GetEnumerator();
		enumerator.MoveNext();
		ITypeDescriptor current = enumerator.Current;
		ITypeDescriptorCollection childTypeDescriptors = current.GetChildTypeDescriptors();
		return GenerateSchema(childTypeDescriptors, view);
	}

	internal static string GenerateSchema(IEnumerable<ITypeDescriptor> fieldTds, IView view)
	{
		View view2 = view as View;
		return GenerateSchema(fieldTds, view.Name, GetXmlNamespaceFromView(view2), view2.MethodInstance);
	}

	private static string GenerateSchema(IEnumerable<ITypeDescriptor> fieldTds, string rootName, string xmlNamespace, IMethodInstance methodInstance)
	{
		StringBuilder stringBuilder = new StringBuilder();
		XmlWriter xmlWriter = CreateXmlWriter(stringBuilder);
		xmlWriter.WriteStartDocument();
		xmlWriter.WriteStartElement("xs", "schema", "http://www.w3.org/2001/XMLSchema");
		xmlWriter.WriteAttributeString("elementFormDefault", "qualified");
		xmlWriter.WriteAttributeString("targetNamespace", xmlNamespace);
		xmlWriter.WriteStartElement("element", "http://www.w3.org/2001/XMLSchema");
		xmlWriter.WriteAttributeString("name", XmlConvert.EncodeLocalName(rootName));
		xmlWriter.WriteStartElement("complexType", "http://www.w3.org/2001/XMLSchema");
		xmlWriter.WriteStartElement("sequence", "http://www.w3.org/2001/XMLSchema");
		foreach (ITypeDescriptor fieldTd in fieldTds)
		{
			CreateSchemaElement(fieldTd, xmlWriter, methodInstance);
		}
		xmlWriter.WriteEndElement();
		xmlWriter.WriteEndElement();
		xmlWriter.WriteEndElement();
		xmlWriter.WriteEndElement();
		xmlWriter.WriteEndDocument();
		xmlWriter.Flush();
		xmlWriter.Close();
		return stringBuilder.ToString();
	}

	private static void CreateElementAnnotations(ITypeDescriptor td, XmlWriter xw, IMethodInstance methodInstance)
	{
		ILocalizedNameDictionary localizedNames = td.GetLocalizedNames();
		if (!td.IsIdentifierSet && !td.IsReadOnly && localizedNames.Count <= 0 && (methodInstance == null || !td.IsLeaf()))
		{
			return;
		}
		xw.WriteStartElement("annotation", "http://www.w3.org/2001/XMLSchema");
		xw.WriteStartElement("appinfo", "http://www.w3.org/2001/XMLSchema");
		xw.WriteAttributeString("source", "http://schemas.microsoft.com/windows/2007/BusinessDataCatalog/Annotations");
		bool flag = false;
		if (td.IsReadOnly)
		{
			xw.WriteStartElement("bdc", "FieldInfo", "http://schemas.microsoft.com/windows/2007/BusinessDataCatalog/Annotations");
			flag = true;
			xw.WriteAttributeString("ReadOnly", "true");
		}
		INamedPropertyDictionary properties = td.GetProperties();
		if (properties.TryGetValue("Size", out var value) && td.GetParameter().TypeReflector.GetDotNetType(td) == typeof(string) && value is int)
		{
			if (!flag)
			{
				xw.WriteStartElement("bdc", "FieldInfo", "http://schemas.microsoft.com/windows/2007/BusinessDataCatalog/Annotations");
				flag = true;
			}
			xw.WriteAttributeString("Size", value.ToString());
		}
		if (properties.TryGetValue("NullEquivalentValueInForms", out value))
		{
			if (!flag)
			{
				xw.WriteStartElement("bdc", "FieldInfo", "http://schemas.microsoft.com/windows/2007/BusinessDataCatalog/Annotations");
				flag = true;
			}
			xw.WriteStartAttribute("NullEquivalentValue");
			Type type = value.GetType();
			SerializeSimpleElement(value, type, xw);
			xw.WriteEndAttribute();
		}
		if (flag)
		{
			xw.WriteEndElement();
		}
		if (td.IsIdentifierSet)
		{
			if (td.IsAssociationSet)
			{
				xw.WriteStartElement("ForeignKeyInfo", "http://schemas.microsoft.com/windows/2007/BusinessDataCatalog/Annotations");
			}
			else
			{
				xw.WriteStartElement("KeyInfo", "http://schemas.microsoft.com/windows/2007/BusinessDataCatalog/Annotations");
			}
			IIdentifier identifier = td.GetIdentifier();
			IEntity entity = identifier.GetEntity();
			xw.WriteAttributeString("EntityNamespace", entity.Namespace);
			xw.WriteAttributeString("EntityName", entity.Name);
			xw.WriteStartAttribute("IdentifierIndex");
			xw.WriteValue(identifier.OrdinalNumber);
			xw.WriteEndAttribute();
			if (td.IsAssociationSet)
			{
				IAssociation association = td.GetAssociation();
				xw.WriteAttributeString("AssociationName", association.Name);
			}
			xw.WriteEndElement();
		}
		if (localizedNames.Count > 0)
		{
			xw.WriteStartElement("LocalizedNames", "http://schemas.microsoft.com/windows/2007/BusinessDataCatalog/Annotations");
			foreach (int key in localizedNames.Keys)
			{
				xw.WriteStartElement("LocalizedName", "http://schemas.microsoft.com/windows/2007/BusinessDataCatalog/Annotations");
				xw.WriteStartAttribute("LCID");
				xw.WriteValue(key);
				xw.WriteEndAttribute();
				xw.WriteString(localizedNames[key]);
				xw.WriteEndElement();
			}
			xw.WriteEndElement();
		}
		if (methodInstance != null && td.IsLeaf())
		{
			ITypeReflector typeReflector = td.GetParameter().TypeReflector;
			Type type2 = typeReflector.GetDotNetType(td);
			if (type2.IsGenericType && type2.GetGenericTypeDefinition() == typeof(Nullable<>))
			{
				type2 = type2.GetGenericArguments()[0];
			}
			if (simpleTypes.ContainsKey(type2) || type2.IsEnum)
			{
				object obj = typeReflector.Instantiate(td, methodInstance);
				xw.WriteStartElement("DefaultValue", "http://schemas.microsoft.com/windows/2007/BusinessDataCatalog/Annotations");
				if (obj == null)
				{
					xw.WriteAttributeString("xsi", "nil", "http://www.w3.org/2001/XMLSchema-instance", "true");
				}
				else
				{
					try
					{
						SerializeSimpleElement(obj, type2, xw);
					}
					catch (InvalidCastException)
					{
						throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_Serialization_InvalidCast"), obj?.GetType(), type2, td.Id, td.Name));
					}
				}
				xw.WriteEndElement();
			}
		}
		xw.WriteEndElement();
		xw.WriteEndElement();
	}

	private static void CreateSchemaElement(ITypeDescriptor td, XmlWriter xw, IMethodInstance methodInstance)
	{
		xw.WriteStartElement("element", "http://www.w3.org/2001/XMLSchema");
		xw.WriteAttributeString("name", XmlConvert.EncodeLocalName(td.Name));
		Type type = td.GetParameter().TypeReflector.GetDotNetType(td);
		bool flag = false;
		if (!td.IsRoot())
		{
			flag = td.GetParentTypeDescriptor().IsCollection;
		}
		string value = "0";
		INamedPropertyDictionary properties = td.GetProperties();
		if (properties.TryGetValue("RequiredInForms", out var value2) && true.Equals(value2))
		{
			value = "1";
		}
		bool flag2 = !type.IsValueType;
		if (type.IsGenericType && type.GetGenericTypeDefinition() == typeof(Nullable<>))
		{
			flag2 = true;
			type = type.GetGenericArguments()[0];
		}
		xw.WriteAttributeString("minOccurs", value);
		xw.WriteAttributeString("maxOccurs", flag ? "unbounded" : "1");
		xw.WriteAttributeString("nillable", flag2 ? "true" : "false");
		if (td.IsLeaf())
		{
			string xmlTypeDescription = GetXmlTypeDescription(type);
			if (xmlTypeDescription.Length == 0)
			{
				CreateElementAnnotations(td, xw, methodInstance);
				AddExtendedTypeDescription(type, xw, td.GetProperties());
			}
			else
			{
				xw.WriteAttributeString("type", xmlTypeDescription);
				CreateElementAnnotations(td, xw, methodInstance);
			}
		}
		else
		{
			CreateElementAnnotations(td, xw, methodInstance);
			xw.WriteStartElement("complexType", "http://www.w3.org/2001/XMLSchema");
			xw.WriteStartElement("sequence", "http://www.w3.org/2001/XMLSchema");
			foreach (ITypeDescriptor childTypeDescriptor in td.GetChildTypeDescriptors())
			{
				CreateSchemaElement(childTypeDescriptor, xw, methodInstance);
			}
			xw.WriteEndElement();
			xw.WriteEndElement();
		}
		xw.WriteEndElement();
	}

	private static string GetXmlTypeDescription(Type type)
	{
		if (!simpleTypes.TryGetValue(type, out var value))
		{
			return string.Empty;
		}
		return value;
	}

	private static void AddExtendedTypeDescription(Type type, XmlWriter xw, INamedPropertyDictionary properties)
	{
		if (type == typeof(Guid))
		{
			xw.WriteStartElement("simpleType", "http://www.w3.org/2001/XMLSchema");
			xw.WriteStartElement("restriction", "http://www.w3.org/2001/XMLSchema");
			xw.WriteAttributeString("base", "xs:string");
			xw.WriteStartElement("pattern", "http://www.w3.org/2001/XMLSchema");
			xw.WriteAttributeString("value", "[a-fA-F0-9]{8}-[a-fA-F0-9]{4}-[a-fA-F0-9]{4}-[a-fA-F0-9]{4}-[a-fA-F0-9]{12}");
			xw.WriteEndElement();
			xw.WriteEndElement();
			xw.WriteEndElement();
		}
		else if (type == typeof(decimal))
		{
			xw.WriteStartElement("simpleType", "http://www.w3.org/2001/XMLSchema");
			xw.WriteStartElement("restriction", "http://www.w3.org/2001/XMLSchema");
			xw.WriteAttributeString("base", "xs:decimal");
			if (properties.TryGetValue("Decimal Digits", out var value))
			{
				int? num = value as int?;
				if (num.HasValue)
				{
					xw.WriteStartElement("fractionDigits", "http://www.w3.org/2001/XMLSchema");
					xw.WriteAttributeString("value", XmlConvert.ToString(num.Value));
					xw.WriteEndElement();
				}
			}
			xw.WriteEndElement();
			xw.WriteEndElement();
		}
		else if (type.IsEnum)
		{
			object[] customAttributes = type.GetCustomAttributes(typeof(FlagsAttribute), inherit: false);
			if (customAttributes.Length == 0)
			{
				xw.WriteStartElement("simpleType", "http://www.w3.org/2001/XMLSchema");
				xw.WriteStartElement("restriction", "http://www.w3.org/2001/XMLSchema");
				xw.WriteAttributeString("base", "xs:string");
				string[] names = Enum.GetNames(type);
				foreach (string value2 in names)
				{
					xw.WriteStartElement("enumeration", "http://www.w3.org/2001/XMLSchema");
					xw.WriteAttributeString("value", value2);
					xw.WriteEndElement();
				}
				xw.WriteEndElement();
				xw.WriteEndElement();
			}
			else
			{
				xw.WriteStartElement("complexType", "http://www.w3.org/2001/XMLSchema");
				xw.WriteStartElement("sequence", "http://www.w3.org/2001/XMLSchema");
				string[] names2 = Enum.GetNames(type);
				foreach (string name in names2)
				{
					xw.WriteStartElement("element", "http://www.w3.org/2001/XMLSchema");
					xw.WriteAttributeString("name", XmlConvert.EncodeLocalName(name));
					xw.WriteAttributeString("type", "xs:boolean");
					xw.WriteEndElement();
				}
				xw.WriteEndElement();
				xw.WriteEndElement();
			}
		}
		else
		{
			xw.WriteStartElement("complexType", "http://www.w3.org/2001/XMLSchema");
			xw.WriteStartElement("sequence", "http://www.w3.org/2001/XMLSchema");
			xw.WriteStartElement("any", "http://www.w3.org/2001/XMLSchema");
			xw.WriteAttributeString("minOccurs", "0");
			xw.WriteAttributeString("maxOccurs", "1");
			xw.WriteAttributeString("processContents", "lax");
			xw.WriteEndElement();
			xw.WriteEndElement();
			xw.WriteEndElement();
		}
	}

	private static XmlWriter CreateXmlWriter(StringBuilder sb)
	{
		XmlWriterSettings xmlWriterSettings = new XmlWriterSettings();
		xmlWriterSettings.CheckCharacters = false;
		xmlWriterSettings.Indent = false;
		xmlWriterSettings.NewLineHandling = NewLineHandling.None;
		xmlWriterSettings.OmitXmlDeclaration = true;
		return XmlWriter.Create(sb, xmlWriterSettings);
	}

	public static string Serialize(ITypeDescriptor td, object dataSource)
	{
		return Serialize(td, dataSource, ignoreInsignificants: false);
	}

	private static string Serialize(ITypeDescriptor td, object dataSource, bool ignoreInsignificants)
	{
		StringBuilder stringBuilder = new StringBuilder();
		XmlWriter xmlWriter = CreateXmlWriter(stringBuilder);
		xmlWriter.WriteStartDocument();
		SerializeElement(td, td.GetParameter().TypeReflector, dataSource, xmlWriter, ignoreInsignificants, GetXmlNamespaceFromTypeDescriptor(td));
		xmlWriter.WriteEndDocument();
		xmlWriter.Close();
		return stringBuilder.ToString();
	}

	public static string Serialize(IView view, object[] dataSources)
	{
		return Serialize(view, dataSources, ignoreSignificants: false);
	}

	public static string Serialize(IView view, object[] dataSources, bool ignoreSignificants)
	{
		View view2 = view as View;
		if (view2.IsOfParameters)
		{
			object[] array = new object[dataSources.Length];
			int num = 0;
			foreach (ITypeDescriptor rootTypeDescriptor in view2.RootTypeDescriptors)
			{
				array[num] = RuleInterpretingTypeReflector.GetParameterRootValue(rootTypeDescriptor, dataSources[num]);
				num++;
			}
			return Serialize(view2.RootTypeDescriptors, array, view, ignoreSignificants);
		}
		object instance = dataSources[0];
		IEnumerator<ITypeDescriptor> enumerator2 = view2.RootTypeDescriptors.GetEnumerator();
		enumerator2.MoveNext();
		ITypeDescriptor current2 = enumerator2.Current;
		ITypeDescriptorCollection childTypeDescriptors = current2.GetChildTypeDescriptors();
		object[] array2 = new object[childTypeDescriptors.Count];
		ITypeReflector typeReflector = current2.GetParameter().TypeReflector;
		int num2 = 0;
		foreach (ITypeDescriptor item in childTypeDescriptors)
		{
			array2[num2++] = typeReflector.Get(item, current2, instance);
		}
		return Serialize(childTypeDescriptors, array2, view, ignoreSignificants);
	}

	internal static string Serialize(IEnumerable<ITypeDescriptor> tds, object[] dataSources, IView view)
	{
		return Serialize(tds, dataSources, view, ignoreInsignificants: false);
	}

	private static string Serialize(IEnumerable<ITypeDescriptor> tds, object[] dataSources, IView view, bool ignoreInsignificants)
	{
		StringBuilder stringBuilder = new StringBuilder();
		int num = 0;
		string xmlNamespaceFromView = GetXmlNamespaceFromView(view);
		string name = view.Name;
		XmlWriter xmlWriter = CreateXmlWriter(stringBuilder);
		xmlWriter.WriteStartDocument();
		xmlWriter.WriteStartElement(XmlConvert.EncodeLocalName(name), xmlNamespaceFromView);
		foreach (ITypeDescriptor td in tds)
		{
			ITypeReflector typeReflector = td.GetParameter().TypeReflector;
			object dataSource = dataSources[num];
			SerializeElement(td, typeReflector, dataSource, xmlWriter, ignoreInsignificants, xmlNamespaceFromView);
			num++;
		}
		if (xmlWriter != null)
		{
			xmlWriter.WriteEndElement();
			xmlWriter.WriteEndDocument();
			xmlWriter.Close();
		}
		return stringBuilder.ToString();
	}

	private static void SerializeElement(ITypeDescriptor td, ITypeReflector tr, object dataSource, XmlWriter xw, bool ignoreInsignificants, string ns)
	{
		if (ignoreInsignificants && (td.Flags & TypeDescriptorFlags.Significant) == 0)
		{
			return;
		}
		xw.WriteStartElement(XmlConvert.EncodeLocalName(td.Name), ns);
		if (dataSource != null)
		{
			Type type = tr.GetDotNetType(td);
			if (type.IsGenericType && type.GetGenericTypeDefinition() == typeof(Nullable<>))
			{
				type = type.GetGenericArguments()[0];
			}
			if (td.IsLeaf() && (simpleTypes.ContainsKey(type) || type.IsEnum))
			{
				try
				{
					SerializeSimpleElement(dataSource, type, xw);
				}
				catch (InvalidCastException)
				{
					throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FieldValueDictionary_Serialization_InvalidCast"), dataSource?.GetType(), type, td.Id, td.Name));
				}
			}
			else if (td.IsLeaf())
			{
				XmlSerializer xmlSerializer = new XmlSerializer(type);
				xmlSerializer.Serialize(xw, dataSource);
			}
			else if (td.IsCollection)
			{
				IEnumerator<ITypeDescriptor> enumerator = td.GetChildTypeDescriptors().GetEnumerator();
				if (enumerator.MoveNext())
				{
					int collectionSize = tr.GetCollectionSize(td, dataSource);
					ITypeDescriptor current = enumerator.Current;
					for (int i = 0; i < collectionSize; i++)
					{
						object dataSource2 = tr.Get(current, td, dataSource, i);
						SerializeElement(current, tr, dataSource2, xw, ignoreInsignificants, ns);
					}
				}
			}
			else
			{
				foreach (ITypeDescriptor childTypeDescriptor in td.GetChildTypeDescriptors())
				{
					SerializeElement(childTypeDescriptor, tr, tr.Get(childTypeDescriptor, td, dataSource), xw, ignoreInsignificants, ns);
				}
			}
		}
		else
		{
			xw.WriteAttributeString("xsi", "nil", "http://www.w3.org/2001/XMLSchema-instance", "true");
		}
		xw.WriteEndElement();
	}

	private static void SerializeSimpleElement(object element, Type type, XmlWriter xw)
	{
		if (type == typeof(bool))
		{
			xw.WriteValue((bool)element);
			return;
		}
		if (type == typeof(byte))
		{
			xw.WriteValue((byte)element);
			return;
		}
		if (type == typeof(char))
		{
			xw.WriteValue((char)element);
			return;
		}
		if (type == typeof(DateTime))
		{
			xw.WriteValue((DateTime)element);
			return;
		}
		if (type == typeof(decimal))
		{
			xw.WriteValue((decimal)element);
			return;
		}
		if (type == typeof(double))
		{
			xw.WriteValue((double)element);
			return;
		}
		if (type == typeof(Guid))
		{
			xw.WriteString(XmlConvert.ToString((Guid)element));
			return;
		}
		if (type == typeof(short))
		{
			xw.WriteValue((short)element);
			return;
		}
		if (type == typeof(int))
		{
			xw.WriteValue((int)element);
			return;
		}
		if (type == typeof(long))
		{
			xw.WriteValue((long)element);
			return;
		}
		if (type == typeof(sbyte))
		{
			xw.WriteValue((sbyte)element);
			return;
		}
		if (type == typeof(float))
		{
			xw.WriteValue((float)element);
			return;
		}
		if (type == typeof(string))
		{
			xw.WriteString((string)element);
			return;
		}
		if (type == typeof(ushort))
		{
			xw.WriteValue((ushort)element);
			return;
		}
		if (type == typeof(uint))
		{
			xw.WriteValue((uint)element);
			return;
		}
		if (type == typeof(ulong))
		{
			xw.WriteValue(XmlConvert.ToString((ulong)element));
			return;
		}
		if (type == typeof(TimeSpan))
		{
			xw.WriteValue(XmlConvert.ToString((TimeSpan)element));
			return;
		}
		if (type == typeof(byte[]))
		{
			xw.WriteValue(Convert.ToBase64String((byte[])element));
			return;
		}
		if (type == typeof(Uri))
		{
			xw.WriteValue(((Uri)element).ToString());
			return;
		}
		if (type.IsEnum)
		{
			object[] customAttributes = type.GetCustomAttributes(typeof(FlagsAttribute), inherit: false);
			if (customAttributes.Length == 0)
			{
				string name = Enum.GetName(type, element);
				if (string.IsNullOrEmpty(name))
				{
					throw new InvalidCastException();
				}
				xw.WriteString(name);
				return;
			}
			long num = ((!(Enum.GetUnderlyingType(type) == typeof(ulong))) ? Convert.ToInt64(element, CultureInfo.InvariantCulture) : ((long)Convert.ToUInt64(element, CultureInfo.InvariantCulture)));
			{
				foreach (object value in Enum.GetValues(type))
				{
					xw.WriteStartElement(XmlConvert.EncodeLocalName(Enum.GetName(type, value)));
					long num2 = ((!(Enum.GetUnderlyingType(type) == typeof(ulong))) ? Convert.ToInt64(value, CultureInfo.InvariantCulture) : ((long)Convert.ToUInt64(value, CultureInfo.InvariantCulture)));
					xw.WriteValue((num2 & num) == num2);
					xw.WriteEndElement();
				}
				return;
			}
		}
		throw new InvalidOperationException();
	}

	private static XmlReader CreateXmlReader(StringReader sr)
	{
		XmlReaderSettings xmlReaderSettings = new XmlReaderSettings();
		xmlReaderSettings.IgnoreComments = true;
		xmlReaderSettings.IgnoreProcessingInstructions = true;
		xmlReaderSettings.CheckCharacters = false;
		xmlReaderSettings.DtdProcessing = DtdProcessing.Prohibit;
		xmlReaderSettings.ValidationType = ValidationType.None;
		xmlReaderSettings.ValidationFlags = XmlSchemaValidationFlags.None;
		return XmlReader.Create(sr, xmlReaderSettings);
	}

	public static object Deserialize(ITypeDescriptor td, string xml, object dataSource)
	{
		using StringReader sr = new StringReader(xml);
		XmlReader xmlReader = CreateXmlReader(sr);
		string xmlNamespaceFromTypeDescriptor = GetXmlNamespaceFromTypeDescriptor(td);
		xmlReader.ReadToFollowing(XmlConvert.EncodeLocalName(td.Name), xmlNamespaceFromTypeDescriptor);
		return DeserializeElement(td, td.GetParameter().TypeReflector, xmlReader, dataSource, xmlNamespaceFromTypeDescriptor);
	}

	public static object[] Deserialize(IView view, string xml, object[] dataSources)
	{
		View view2 = view as View;
		if (view2.IsOfParameters)
		{
			object[] array = Deserialize(view2.RootTypeDescriptors, xml, dataSources, view);
			object[] array2 = new object[array.Length];
			int num = 0;
			{
				foreach (ITypeDescriptor rootTypeDescriptor in view2.RootTypeDescriptors)
				{
					array2[num] = RuleInterpretingTypeReflector.SetParameterRootValue(rootTypeDescriptor, array[num]);
					num++;
				}
				return array2;
			}
		}
		object instance = dataSources[0];
		IEnumerator<ITypeDescriptor> enumerator2 = view2.RootTypeDescriptors.GetEnumerator();
		enumerator2.MoveNext();
		ITypeDescriptor current2 = enumerator2.Current;
		ITypeDescriptorCollection childTypeDescriptors = current2.GetChildTypeDescriptors();
		object[] array3 = new object[childTypeDescriptors.Count];
		ITypeReflector typeReflector = current2.GetParameter().TypeReflector;
		int num2 = 0;
		foreach (ITypeDescriptor item in childTypeDescriptors)
		{
			array3[num2++] = typeReflector.Get(item, current2, instance);
		}
		array3 = Deserialize(childTypeDescriptors, xml, array3, view);
		instance = typeReflector.Instantiate(current2);
		num2 = 0;
		foreach (ITypeDescriptor item2 in childTypeDescriptors)
		{
			typeReflector.Set(item2, current2, ref instance, array3[num2++]);
		}
		return new object[1] { instance };
	}

	internal static object[] Deserialize(IEnumerable<ITypeDescriptor> tds, string xml, object[] dataSources, IView view)
	{
		string name = view.Name;
		XmlReader xmlReader = null;
		StringReader stringReader = null;
		object[] array = new object[dataSources.Length];
		int num = 0;
		string xmlNamespaceFromView = GetXmlNamespaceFromView(view);
		try
		{
			stringReader = new StringReader(xml);
			xmlReader = CreateXmlReader(stringReader);
			xmlReader.ReadToFollowing(XmlConvert.EncodeLocalName(name), xmlNamespaceFromView);
			xmlReader.ReadStartElement();
			foreach (ITypeDescriptor td in tds)
			{
				array[num] = DeserializeElement(td, td.GetParameter().TypeReflector, xmlReader, dataSources[num], xmlNamespaceFromView);
				num++;
			}
			return array;
		}
		finally
		{
			if (xmlReader != null)
			{
				if (xmlReader.NodeType == XmlNodeType.EndElement)
				{
					xmlReader.ReadEndElement();
				}
				xmlReader.Close();
			}
			stringReader?.Dispose();
		}
	}

	private static bool SeekElement(XmlReader xr, string localName, string ns)
	{
		while (xr.NodeType != XmlNodeType.Element && xr.NodeType != XmlNodeType.EndElement && xr.Read())
		{
		}
		return xr.IsStartElement(localName, ns);
	}

	private static object DeserializeElement(ITypeDescriptor td, ITypeReflector tr, XmlReader xr, object dataSource, string ns)
	{
		object instance = null;
		string text = XmlConvert.EncodeLocalName(td.Name);
		if (SeekElement(xr, text, ns))
		{
			bool flag = true;
			if (xr.HasAttributes)
			{
				string attribute = xr.GetAttribute("nil", "http://www.w3.org/2001/XMLSchema-instance");
				if (attribute != null)
				{
					flag = !XmlConvert.ToBoolean(attribute);
				}
			}
			bool isEmptyElement = xr.IsEmptyElement;
			xr.ReadStartElement();
			if (flag)
			{
				Type type = tr.GetDotNetType(td);
				if (type.IsGenericType && type.GetGenericTypeDefinition() == typeof(Nullable<>))
				{
					type = type.GetGenericArguments()[0];
				}
				if (simpleTypes.ContainsKey(type) || type.IsEnum)
				{
					instance = DeserializeSimpleElement(type, xr, ns);
				}
				else if (td.IsLeaf())
				{
					XmlSerializer xmlSerializer = new XmlSerializer(type);
					instance = xmlSerializer.Deserialize(xr);
					while ((xr.NodeType != XmlNodeType.EndElement || xr.Name != text || xr.NamespaceURI != ns) && xr.Read())
					{
					}
				}
				else if (td.IsCollection)
				{
					IEnumerator<ITypeDescriptor> enumerator = td.GetChildTypeDescriptors().GetEnumerator();
					if (enumerator.MoveNext())
					{
						IList list = new ArrayList();
						ITypeDescriptor current = enumerator.Current;
						string localName = XmlConvert.EncodeLocalName(current.Name);
						while (SeekElement(xr, localName, ns))
						{
							object value = DeserializeElement(current, tr, xr, null, ns);
							list.Add(value);
						}
						instance = tr.Instantiate(td, list.Count);
						for (int i = 0; i < list.Count; i++)
						{
							tr.Set(current, td, ref instance, list[i], i);
						}
					}
				}
				else
				{
					instance = tr.Instantiate(td);
					foreach (ITypeDescriptor childTypeDescriptor in td.GetChildTypeDescriptors())
					{
						object value2 = DeserializeElement(childTypeDescriptor, tr, xr, instance, ns);
						tr.Set(childTypeDescriptor, td, ref instance, value2);
					}
				}
			}
			if (!isEmptyElement)
			{
				SeekElement(xr, text, ns);
				xr.ReadEndElement();
			}
		}
		return instance;
	}

	private static object DeserializeSimpleElement(Type type, XmlReader xr, string ns)
	{
		object obj = null;
		if (type == typeof(bool))
		{
			return xr.ReadContentAsBoolean();
		}
		checked
		{
			if (type == typeof(byte))
			{
				return (byte)xr.ReadContentAsInt();
			}
			if (type == typeof(char))
			{
				return XmlConvert.ToChar(xr.ReadContentAsString());
			}
			if (type == typeof(DateTime))
			{
				return xr.ReadContentAsDateTime();
			}
			if (type == typeof(decimal))
			{
				return xr.ReadContentAsDecimal();
			}
			if (type == typeof(double))
			{
				return xr.ReadContentAsDouble();
			}
			if (type == typeof(Guid))
			{
				return XmlConvert.ToGuid(xr.ReadContentAsString());
			}
			if (type == typeof(short))
			{
				return (short)xr.ReadContentAsInt();
			}
			if (type == typeof(int))
			{
				return xr.ReadContentAsInt();
			}
			if (type == typeof(long))
			{
				return xr.ReadContentAsLong();
			}
			if (type == typeof(sbyte))
			{
				return (sbyte)xr.ReadContentAsInt();
			}
			if (type == typeof(float))
			{
				return xr.ReadContentAsFloat();
			}
			if (type == typeof(string))
			{
				return xr.ReadContentAsString();
			}
			if (type == typeof(ushort))
			{
				return (ushort)xr.ReadContentAsInt();
			}
			if (type == typeof(uint))
			{
				return (uint)xr.ReadContentAsLong();
			}
			if (type == typeof(ulong))
			{
				return XmlConvert.ToUInt64(xr.ReadContentAsString());
			}
			if (type == typeof(TimeSpan))
			{
				return XmlConvert.ToTimeSpan(xr.ReadContentAsString());
			}
			if (type == typeof(byte[]))
			{
				return Convert.FromBase64String(xr.ReadContentAsString());
			}
			if (type == typeof(Uri))
			{
				return new Uri(xr.ReadContentAsString());
			}
		}
		if (type.IsEnum)
		{
			object[] customAttributes = type.GetCustomAttributes(typeof(FlagsAttribute), inherit: false);
			if (customAttributes.Length == 0)
			{
				return Enum.Parse(type, xr.ReadContentAsString(), ignoreCase: false);
			}
			long num = 0L;
			foreach (object value in Enum.GetValues(type))
			{
				if (SeekElement(xr, XmlConvert.EncodeLocalName(Enum.GetName(type, value)), ns))
				{
					xr.ReadStartElement();
					if (xr.ReadContentAsBoolean())
					{
						long num2 = ((!(Enum.GetUnderlyingType(type) == typeof(ulong))) ? Convert.ToInt64(value, CultureInfo.InvariantCulture) : ((long)Convert.ToUInt64(value, CultureInfo.InvariantCulture)));
						num |= num2;
					}
					xr.ReadEndElement();
				}
			}
			if (Enum.GetUnderlyingType(type) == typeof(ulong))
			{
				return Enum.ToObject(type, (ulong)num);
			}
			return Enum.ToObject(type, num);
		}
		throw new InvalidOperationException();
	}

	public static byte[] CalculateHashCode(ITypeDescriptor td, object dataSource)
	{
		return GetHashAlgorithm().ComputeHash(Encoding.Unicode.GetBytes(Serialize(td, dataSource, ignoreInsignificants: true)));
	}

	public static byte[] CalculateHashCode(IView view, object[] dataSources)
	{
		return GetHashAlgorithm().ComputeHash(Encoding.Unicode.GetBytes(Serialize(view, dataSources, ignoreSignificants: true)));
	}

	internal static byte[] CalculateHashCode(IEnumerable<ITypeDescriptor> tds, object[] dataSources, IView view)
	{
		return GetHashAlgorithm().ComputeHash(Encoding.Unicode.GetBytes(Serialize(tds, dataSources, view, ignoreInsignificants: true)));
	}

	internal static HashAlgorithm GetHashAlgorithm()
	{
		if (hashAlgorithm == null)
		{
			hashAlgorithm = SHA512.Create();
		}
		return hashAlgorithm;
	}
}
