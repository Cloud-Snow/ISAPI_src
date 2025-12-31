using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Security.Permissions;
using System.Text;
using System.Xml.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Infrastructure;

/// <summary>Provides encoding and decoding of entity instance identifiers.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class EntityInstanceIdEncoder
{
	private const string prefix = "__";

	private static ushort[] masks;

	private static char[] hexChars;

	private static byte[] revHexChars;

	private static Type[] types;

	private static MethodInfo[] parseMethods;

	private static IDictionary<Type, byte> typeHash;

	static EntityInstanceIdEncoder()
	{
		masks = new ushort[4] { 15, 240, 3840, 61440 };
		hexChars = new char[16]
		{
			'0', '1', '2', '3', '4', '5', '6', '7', '8', '9',
			'a', 'b', 'c', 'd', 'e', 'f'
		};
		revHexChars = new byte[55];
		types = new Type[16];
		parseMethods = new MethodInfo[14];
		typeHash = new Dictionary<Type, byte>();
		checked
		{
			lock (masks)
			{
				byte b = 0;
				for (b = 0; b < 10; b = (byte)unchecked((int)checked(unchecked((uint)b) + 1u)))
				{
					revHexChars[b] = b;
				}
				for (byte b2 = 49; b2 <= 54; b2 = (byte)unchecked((int)checked(unchecked((uint)b2) + 1u)))
				{
					byte[] array = revHexChars;
					byte num = b2;
					byte num2 = b;
					b = (byte)unchecked((int)checked(unchecked((uint)num2) + 1u));
					array[num] = num2;
				}
				b = 0;
				Type[] array2 = types;
				byte num3 = b;
				b = (byte)unchecked((int)checked(unchecked((uint)num3) + 1u));
				array2[num3] = typeof(bool);
				Type[] array3 = types;
				byte num4 = b;
				b = (byte)unchecked((int)checked(unchecked((uint)num4) + 1u));
				array3[num4] = typeof(byte);
				Type[] array4 = types;
				byte num5 = b;
				b = (byte)unchecked((int)checked(unchecked((uint)num5) + 1u));
				array4[num5] = typeof(DateTime);
				Type[] array5 = types;
				byte num6 = b;
				b = (byte)unchecked((int)checked(unchecked((uint)num6) + 1u));
				array5[num6] = typeof(decimal);
				Type[] array6 = types;
				byte num7 = b;
				b = (byte)unchecked((int)checked(unchecked((uint)num7) + 1u));
				array6[num7] = typeof(double);
				Type[] array7 = types;
				byte num8 = b;
				b = (byte)unchecked((int)checked(unchecked((uint)num8) + 1u));
				array7[num8] = typeof(short);
				Type[] array8 = types;
				byte num9 = b;
				b = (byte)unchecked((int)checked(unchecked((uint)num9) + 1u));
				array8[num9] = typeof(int);
				Type[] array9 = types;
				byte num10 = b;
				b = (byte)unchecked((int)checked(unchecked((uint)num10) + 1u));
				array9[num10] = typeof(long);
				Type[] array10 = types;
				byte num11 = b;
				b = (byte)unchecked((int)checked(unchecked((uint)num11) + 1u));
				array10[num11] = typeof(sbyte);
				Type[] array11 = types;
				byte num12 = b;
				b = (byte)unchecked((int)checked(unchecked((uint)num12) + 1u));
				array11[num12] = typeof(float);
				Type[] array12 = types;
				byte num13 = b;
				b = (byte)unchecked((int)checked(unchecked((uint)num13) + 1u));
				array12[num13] = typeof(string);
				Type[] array13 = types;
				byte num14 = b;
				b = (byte)unchecked((int)checked(unchecked((uint)num14) + 1u));
				array13[num14] = typeof(ushort);
				Type[] array14 = types;
				byte num15 = b;
				b = (byte)unchecked((int)checked(unchecked((uint)num15) + 1u));
				array14[num15] = typeof(uint);
				Type[] array15 = types;
				byte num16 = b;
				b = (byte)unchecked((int)checked(unchecked((uint)num16) + 1u));
				array15[num16] = typeof(ulong);
				Type[] array16 = types;
				byte num17 = b;
				b = (byte)unchecked((int)checked(unchecked((uint)num17) + 1u));
				array16[num17] = typeof(Guid);
				Type[] array17 = types;
				byte num18 = b;
				b = (byte)unchecked((int)checked(unchecked((uint)num18) + 1u));
				array17[num18] = typeof(object);
				b = 0;
				Type[] array18 = types;
				foreach (Type key in array18)
				{
					IDictionary<Type, byte> dictionary = typeHash;
					byte num19 = b;
					b = (byte)unchecked((int)checked(unchecked((uint)num19) + 1u));
					dictionary[key] = num19;
				}
				for (b = 0; b < types.Length; b = (byte)unchecked((int)checked(unchecked((uint)b) + 1u)))
				{
					if (!types[b].Equals(typeof(string)) && !types[b].Equals(typeof(object)) && !types[b].Equals(typeof(Guid)))
					{
						parseMethods[b] = types[b].GetMethod("Parse", BindingFlags.Static | BindingFlags.Public, null, new Type[1] { typeof(string) }, null);
					}
				}
			}
		}
	}

	/// <summary>Encodes entity instance identifiers.</summary>
	/// <returns>An encoded identifier value.</returns>
	/// <param name="subIdentifiers">The identifier to be encoded.</param>
	public static string EncodeEntityInstanceId(object[] subIdentifiers)
	{
		if (subIdentifiers == null)
		{
			throw new ArgumentNullException("subIdentifiers");
		}
		if (subIdentifiers.Length > 25)
		{
			throw new ArgumentOutOfRangeException("subIdentifiers", "Need less than 26 subIdentifiers");
		}
		StringBuilder stringBuilder = new StringBuilder("__");
		stringBuilder.Append((char)checked((ushort)(subIdentifiers.Length + 97)));
		for (int i = 0; i < subIdentifiers.Length; i = checked(i + 1))
		{
			Type type = ((subIdentifiers[i] != null) ? subIdentifiers[i].GetType() : typeof(object));
			if (typeHash.ContainsKey(type))
			{
				char value = (char)checked((ushort)(typeHash[type] + 97));
				stringBuilder.Append(value);
			}
			else
			{
				type = typeof(object);
				char value2 = (char)checked((ushort)(typeHash[type] + 97));
				stringBuilder.Append(value2);
			}
			string text = null;
			if (type.Equals(typeof(string)))
			{
				text = (string)subIdentifiers[i];
			}
			else if (type.Equals(typeof(DateTime)))
			{
				text = ((DateTime)subIdentifiers[i]).Ticks.ToString(NumberFormatInfo.InvariantInfo);
			}
			else if (type.Equals(typeof(Guid)))
			{
				text = subIdentifiers[i].ToString();
			}
			else if (type.Equals(typeof(object)))
			{
				if (subIdentifiers[i] == null)
				{
					text = "null";
				}
				else
				{
					XmlSerializer xmlSerializer = new XmlSerializer(subIdentifiers[i].GetType());
					TextWriter textWriter = new StringWriter(CultureInfo.InvariantCulture);
					xmlSerializer.Serialize(textWriter, subIdentifiers[i]);
					text = textWriter.ToString();
					textWriter.Close();
					text = subIdentifiers[i].GetType().AssemblyQualifiedName + ":" + text;
				}
			}
			else
			{
				text = subIdentifiers[i].ToString();
			}
			if (!type.Equals(typeof(Guid)))
			{
				HexEncode((char)checked((ushort)(text.Length << 2)), stringBuilder);
				HexEncode(text, stringBuilder);
			}
			else
			{
				HexEncode((char)checked((ushort)text.Length), stringBuilder);
				stringBuilder.Append(text);
			}
		}
		return stringBuilder.ToString();
	}

	/// <summary>Decodes entity instance identifiers.</summary>
	/// <returns>An array of identifier values.</returns>
	/// <param name="encodedId">The encoded identifier column. </param>
	public static object[] DecodeEntityInstanceId(string encodedId)
	{
		if (string.IsNullOrEmpty(encodedId))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_EntityInstanceIdEncoder_IdNull), "encodedId");
		}
		int num = 0;
		checked
		{
			if (encodedId.StartsWith("__", StringComparison.Ordinal))
			{
				num = "__".Length;
				try
				{
					char c = encodedId[num++];
					object[] array = new object[c - 97];
					for (int i = 0; i < array.Length; i++)
					{
						char c2;
						Type type;
						char c3;
						unchecked
						{
							c2 = (char)checked((ushort)(encodedId[num++] - 97));
							type = types[(uint)c2];
							c3 = HexDecode(encodedId, num);
						}
						num += 4;
						string text = ((!type.Equals(typeof(Guid))) ? HexDecode(encodedId, num, c3).ToString() : encodedId.Substring(num, c3));
						num += c3;
						if (type.Equals(typeof(string)))
						{
							array[i] = text;
						}
						else if (type.Equals(typeof(DateTime)))
						{
							array[i] = new DateTime(long.Parse(text, NumberFormatInfo.InvariantInfo));
						}
						else if (type.Equals(typeof(Guid)))
						{
							array[i] = new Guid(text);
						}
						else if (type.Equals(typeof(object)))
						{
							if (text.Equals("null", StringComparison.OrdinalIgnoreCase))
							{
								array[i] = null;
								continue;
							}
							int num2 = text.IndexOf(':');
							string typeName = text.Substring(0, num2);
							string s = text.Substring(num2 + 1, text.Length - num2 - 1);
							XmlSerializer xmlSerializer = new XmlSerializer(Type.GetType(typeName, throwOnError: true));
							TextReader textReader = new StringReader(s);
							array[i] = xmlSerializer.Deserialize(textReader);
							textReader.Close();
						}
						else
						{
							array[i] = parseMethods[unchecked((uint)c2)].Invoke(null, new object[1] { text });
						}
					}
					return array;
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(930642533u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Rethrowing exception: Error decoding EntityInstanceId '" + encodedId + "': " + ex.ToString());
					throw;
				}
			}
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_EntityInstanceIdEncoder_BadEncoding), new object[1] { encodedId }));
		}
	}

	/// <summary>Determines whether an identifier is encoded.</summary>
	/// <returns>true if the identifier is encoded; otherwise, false.</returns>
	/// <param name="candidateIdentifier">The identifier to be checked.</param>
	public static bool IsEncodedIdentifier(string candidateIdentifier)
	{
		if (candidateIdentifier == null)
		{
			throw new ArgumentNullException("candidateIdentifier");
		}
		return candidateIdentifier.StartsWith("__", StringComparison.Ordinal);
	}

	private static void HexEncode(string data, StringBuilder buf)
	{
		for (int i = 0; i < data.Length; i = checked(i + 1))
		{
			HexEncode(data[i], buf);
		}
	}

	private static void HexEncode(char chr, StringBuilder buf)
	{
		for (int i = 0; i < 4; i = checked(i + 1))
		{
			buf.Append(hexChars[(chr & masks[i]) >> (i << 2)]);
		}
	}

	private static StringBuilder HexDecode(string data, int index, int charsToRead)
	{
		StringBuilder stringBuilder = new StringBuilder(charsToRead >> 2);
		checked
		{
			for (int i = index; i < index + charsToRead; i += 4)
			{
				char value = HexDecode(data, i);
				stringBuilder.Append(value);
			}
			return stringBuilder;
		}
	}

	private static char HexDecode(string data, int index)
	{
		char c = '\0';
		for (int i = 0; i < 4; i = checked(i + 1))
		{
			byte b = revHexChars[checked(data[i + index] - 48)];
			c = (char)checked((ushort)(c | (b << (i << 2))));
		}
		return c;
	}
}
