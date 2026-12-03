using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;

namespace OkelyOffice.Core
{
    /// <summary>Reads complete style definitions from Word's supported Flat OPC range export.</summary>
    public static class WordStyleXml
    {
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        public static Dictionary<string, string> ReadAll(string xml)
        {
            return ParseStyles(xml).Values.ToDictionary(NameOf, Canonical, StringComparer.OrdinalIgnoreCase);
        }

        public static Dictionary<string, string> ReadTableClosure(string xml, string displayName)
        {
            var document = XDocument.Parse(xml);
            string id = document.Descendants(W + "tblStyle").Select(n => (string)n.Attribute(W + "val")).FirstOrDefault();
            return ReadClosure(xml, displayName, id);
        }

        public static Dictionary<string, string> ReadClosure(string xml, string displayName, string styleId = null)
        {
            var styles = ParseStyles(xml);
            XElement root = styleId != null && styles.TryGetValue(styleId, out XElement byId) ? byId
                : styles.Values.FirstOrDefault(n => string.Equals(NameOf(n), displayName, StringComparison.OrdinalIgnoreCase));
            if (root == null && styleId == null)
                root = styles.Values.FirstOrDefault(n => (string)n.Attribute(W + "type") == "table" && (string)n.Attribute(W + "default") == "1");
            if (root == null) throw new InvalidOperationException("The table style XML could not be identified.");
            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var visited = new HashSet<string>(StringComparer.Ordinal);
            void Visit(XElement node)
            {
                string id = (string)node.Attribute(W + "styleId");
                if (!visited.Add(id)) return;
                foreach (XElement dependency in node.Elements().Where(n => n.Name == W + "basedOn" || n.Name == W + "link" || n.Name == W + "next"))
                {
                    string depId = (string)dependency.Attribute(W + "val");
                    if (!styles.TryGetValue(depId ?? "", out XElement dep)) throw new InvalidOperationException("A dependent style definition is missing.");
                    Visit(dep);
                }
                result.Add(NameOf(node), Canonical(node));
            }
            Visit(root);
            return result;
        }

        public static bool Equivalent(IDictionary<string, string> expected, IDictionary<string, string> actual) =>
            expected.Count == actual.Count && expected.All(p => actual.TryGetValue(p.Key, out string value) && value == p.Value);

        private static Dictionary<string, XElement> ParseStyles(string xml)
        {
            return XDocument.Parse(xml).Descendants(W + "style").ToDictionary(n => (string)n.Attribute(W + "styleId"), StringComparer.Ordinal);
        }

        private static string NameOf(XElement style) => (string)style.Element(W + "name")?.Attribute(W + "val")
            ?? throw new InvalidOperationException("A style name is missing from the XML.");

        private static string Canonical(XElement node) => Normalize(node).ToString(SaveOptions.DisableFormatting);
        private static XElement Normalize(XElement node) => new XElement(node.Name,
            node.Attributes().Where(a => !a.IsNamespaceDeclaration).OrderBy(a => a.Name.ToString(), StringComparer.Ordinal).Select(a => new XAttribute(a)),
            node.Nodes().Where(n => !(n is XText text) || !string.IsNullOrWhiteSpace(text.Value)).Select(n => n is XElement child ? (object)Normalize(child) : n));
    }
}
