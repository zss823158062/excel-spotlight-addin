using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;

namespace XdExcelSpotlight
{
    internal enum SpotlightMode
    {
        Off = 0,
        Always = 1,
        OnSearch = 2
    }

    internal enum HighlightAxis
    {
        Both = 0,
        RowOnly = 1,
        ColOnly = 2
    }

    internal sealed class PresetColor
    {
        public string Id;
        public string Label;
        public Color Color;

        public PresetColor(string id, string label, int r, int g, int b)
        {
            Id = id;
            Label = label;
            Color = Color.FromArgb(r, g, b);
        }
    }

    internal sealed class SpotlightConfig
    {
        public static readonly PresetColor[] Presets = new PresetColor[]
        {
            new PresetColor("colorBlue",   "天空蓝 (默认)", 46, 134, 222),
            new PresetColor("colorGreen",  "薄荷绿",        39, 174, 96),
            new PresetColor("colorYellow", "暖阳黄",        241, 196, 15),
            new PresetColor("colorPurple", "淡雅紫",        142, 68, 173),
            new PresetColor("colorPink",   "玫瑰粉",        231, 76, 60),
            new PresetColor("colorGray",   "商务灰",        93, 109, 126)
        };

        public SpotlightMode Mode = SpotlightMode.Always;
        public HighlightAxis Axis = HighlightAxis.Both;
        public Color BaseColor = Color.FromArgb(46, 134, 222);
        public string ColorKey = "colorBlue";
        public int AlphaPercent = 22; // 14 / 22 / 34 / 46
        public bool ShowActiveBorder = true;

        public byte FillAlpha
        {
            get
            {
                int a = (int)Math.Round(AlphaPercent * 255.0 / 100.0);
                if (a < 15) a = 15;
                if (a > 180) a = 180;
                return (byte)a;
            }
        }

        public static string DataDir
        {
            get
            {
                string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                return Path.Combine(local, "XdExcelSpotlight");
            }
        }

        private static string ConfigPath
        {
            get { return Path.Combine(DataDir, "config.ini"); }
        }

        public static SpotlightConfig Load()
        {
            var cfg = new SpotlightConfig();
            try
            {
                if (!File.Exists(ConfigPath))
                    return cfg;

                foreach (string rawLine in File.ReadAllLines(ConfigPath))
                {
                    string line = rawLine.Trim();
                    if (line.Length == 0 || line.StartsWith("#")) continue;
                    int eq = line.IndexOf('=');
                    if (eq <= 0) continue;

                    string k = line.Substring(0, eq).Trim();
                    string v = line.Substring(eq + 1).Trim();

                    if (k == "Mode")
                    {
                        int m;
                        if (int.TryParse(v, out m) && Enum.IsDefined(typeof(SpotlightMode), m))
                            cfg.Mode = (SpotlightMode)m;
                    }
                    else if (k == "Axis")
                    {
                        int ax;
                        if (int.TryParse(v, out ax) && Enum.IsDefined(typeof(HighlightAxis), ax))
                            cfg.Axis = (HighlightAxis)ax;
                    }
                    else if (k == "ColorHex")
                    {
                        int rgb;
                        if (v.StartsWith("#")) v = v.Substring(1);
                        if (v.Length == 6 && int.TryParse(v, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out rgb))
                            cfg.BaseColor = Color.FromArgb((rgb >> 16) & 0xFF, (rgb >> 8) & 0xFF, rgb & 0xFF);
                    }
                    else if (k == "ColorKey")
                    {
                        cfg.ColorKey = v;
                    }
                    else if (k == "AlphaPercent")
                    {
                        int ap;
                        if (int.TryParse(v, out ap) && ap >= 8 && ap <= 70)
                            cfg.AlphaPercent = ap;
                    }
                    else if (k == "ShowActiveBorder")
                    {
                        bool b;
                        if (bool.TryParse(v, out b))
                            cfg.ShowActiveBorder = b;
                    }
                }
            }
            catch
            {
                // Ignore corrupted config; fall back to defaults
            }
            return cfg;
        }

        public void Save()
        {
            try
            {
                Directory.CreateDirectory(DataDir);
                string hex = string.Format("{0:X2}{1:X2}{2:X2}", BaseColor.R, BaseColor.G, BaseColor.B);
                var lines = new List<string>
                {
                    "# Excel 聚光灯 (中文增强版) 用户配置",
                    "Mode=" + ((int)Mode).ToString(CultureInfo.InvariantCulture),
                    "Axis=" + ((int)Axis).ToString(CultureInfo.InvariantCulture),
                    "ColorKey=" + (ColorKey ?? "custom"),
                    "ColorHex=#" + hex,
                    "AlphaPercent=" + AlphaPercent.ToString(CultureInfo.InvariantCulture),
                    "ShowActiveBorder=" + ShowActiveBorder.ToString()
                };
                File.WriteAllLines(ConfigPath, lines.ToArray());
            }
            catch
            {
                // Best-effort persistence
            }
        }
    }
}
