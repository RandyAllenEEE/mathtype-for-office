using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Xml;

public static class MathTypeMathML
{
    public static string Signature(string mathml)
    {
        var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
        var document = new XmlDocument { XmlResolver = null };
        using (var reader = XmlReader.Create(new StringReader(mathml), settings)) document.Load(reader);
        if (document.DocumentElement == null || document.DocumentElement.LocalName != "math")
            throw new FormatException("Expected a MathML math root.");
        return Node(document.DocumentElement);
    }

    private static List<XmlElement> Children(XmlElement element)
    {
        var result = new List<XmlElement>();
        foreach (XmlNode node in element.ChildNodes) if (node is XmlElement) result.Add((XmlElement)node);
        return result;
    }

    private static string Text(string value)
    {
        var result = new StringBuilder();
        // MathType splits identifiers into multiple token elements. Token segmentation and whitespace
        // are representational differences; template argument boundaries below are never discarded.
        foreach (char c in value) if (!Char.IsWhiteSpace(c)) result.Append("#").Append(((int)c).ToString("X4"));
        return result.ToString();
    }

    private static string Node(XmlElement element)
    {
        string name = element.LocalName;
        var children = Children(element);
        if (name == "annotation" || name == "annotation-xml") return "";
        if (name == "semantics")
        {
            foreach (var child in children) if (child.LocalName != "annotation" && child.LocalName != "annotation-xml") return Node(child);
            throw new FormatException("MathML semantics has no presentation expression.");
        }
        if (name == "math" || name == "mrow" || name == "mstyle")
        {
            var row = new StringBuilder();
            foreach (var child in children) row.Append(Node(child));
            return row.ToString();
        }
        if (name == "mi" || name == "mn" || name == "mo" || name == "mtext" || name == "ms") return Text(element.InnerText);
        if (name == "mspace") return "";
        if (name == "mfenced")
        {
            string open = element.HasAttribute("open") ? element.GetAttribute("open") : "(";
            string close = element.HasAttribute("close") ? element.GetAttribute("close") : ")";
            string separators = element.HasAttribute("separators") ? element.GetAttribute("separators") : ",";
            separators = String.Join("", separators.Split((char[])null, StringSplitOptions.RemoveEmptyEntries));
            var fence = new StringBuilder(Text(open));
            for (int i = 0; i < children.Count; ++i)
            {
                if (i > 0 && separators.Length > 0) fence.Append(Text(separators[Math.Min(i - 1, separators.Length - 1)].ToString()));
                fence.Append(Node(children[i]));
            }
            return fence.Append(Text(close)).ToString();
        }
        var result = new StringBuilder(name);
        foreach (string attribute in new [] { "linethickness", "bevelled", "accent", "accentunder" })
        {
            string value = element.GetAttribute(attribute);
            if (value != "" && value != "false" && !(attribute == "linethickness" && value == "medium"))
                result.Append("@").Append(attribute).Append("=").Append(value);
        }
        result.Append("(");
        if (name == "mtd" || name == "msqrt" || name == "mphantom" || name == "mpadded" || name == "menclose")
        {
            // MathML defines an inferred row for these elements: an explicit mrow is equivalent.
            result.Append("[");
            foreach (var child in children) result.Append(Node(child));
            result.Append("]");
        }
        else foreach (var child in children) result.Append("[").Append(Node(child)).Append("]");
        return result.Append(")").ToString();
    }
}
