$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing

$root = "C:\Users\ikram\.gemini\antigravity\scratch\educational-video-podcast-deck"
$assetsDir = Join-Path $root "assets"
New-Item -ItemType Directory -Force -Path $assetsDir | Out-Null

# 1. Convert hero_mic_1797433760070.jpg -> transparent hero_mic.png using C# LockBits flood-fill from outer corners
$csharp = @"
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

public class AssetRenderer
{
    public static void MakeScallopedMicPng(string srcPath, string dstPath)
    {
        using (var src = new Bitmap(srcPath))
        {
            int w = src.Width;
            int h = src.Height;
            using (var bmp = new Bitmap(w, h, PixelFormat.Format32bppArgb))
            {
                using (var g = Graphics.FromImage(bmp))
                {
                    g.DrawImage(src, 0, 0, w, h);
                }

                var rect = new Rectangle(0, 0, w, h);
                var data = bmp.LockBits(rect, ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
                int stride = data.Stride;
                byte[] px = new byte[stride * h];
                Marshal.Copy(data.Scan0, px, 0, px.Length);

                bool[] visited = new bool[w * h];
                var q = new Queue<int>();
                int[] seeds = new int[] { 0, w - 1, (h - 1) * w, h * w - 1 };
                foreach (int s in seeds) { visited[s] = true; q.Enqueue(s); }

                int cx = w / 2;
                int cy = h / 2;
                double minShieldRadius = w * 0.36; // Never eat inside the pink circle/scallop core

                while (q.Count > 0)
                {
                    int idx = q.Dequeue();
                    int x = idx % w;
                    int y = idx / w;
                    int p = y * stride + x * 4;
                    byte b = px[p];
                    byte gCol = px[p + 1];
                    byte r = px[p + 2];

                    double dist = Math.Sqrt((x - cx) * (x - cx) + (y - cy) * (y - cy));
                    int lum = (r + gCol + b) / 3;
                    int maxDiff = Math.Max(Math.Abs(r - gCol), Math.Max(Math.Abs(gCol - b), Math.Abs(r - b)));

                    // Background outside the scalloped sticker is neutral near-white / light shadow (>236)
                    if (dist > minShieldRadius && lum >= 235 && maxDiff <= 12)
                    {
                        // Smooth fade for subtle outer shadow pixels (235..252)
                        if (lum >= 250)
                        {
                            px[p + 3] = 0;
                        }
                        else
                        {
                            int alpha = (int)((250 - lum) / 15.0 * 110.0);
                            px[p + 3] = (byte)Math.Max(0, Math.Min(255, alpha));
                        }

                        int[] nx = new int[] { x - 1, x + 1, x, x };
                        int[] ny = new int[] { y, y, y - 1, y + 1 };
                        for (int k = 0; k < 4; k++)
                        {
                            int xx = nx[k], yy = ny[k];
                            if (xx >= 0 && xx < w && yy >= 0 && yy < h)
                            {
                                int nidx = yy * w + xx;
                                if (!visited[nidx])
                                {
                                    visited[nidx] = true;
                                    q.Enqueue(nidx);
                                }
                            }
                        }
                    }
                }

                Marshal.Copy(px, 0, data.Scan0, px.Length);
                bmp.UnlockBits(data);

                // Downscale cleanly to 720x720 for crisp lightweight embedding
                using (var finalBmp = new Bitmap(720, 720, PixelFormat.Format32bppArgb))
                {
                    using (var g2 = Graphics.FromImage(finalBmp))
                    {
                        g2.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        g2.SmoothingMode = SmoothingMode.HighQuality;
                        g2.DrawImage(bmp, 0, 0, 720, 720);
                    }
                    finalBmp.Save(dstPath, ImageFormat.Png);
                }
            }
        }
    }

    public static void RenderStudioBackground(string dstPath, bool isCover)
    {
        int w = 1920, h = 1080;
        using (var bmp = new Bitmap(w, h, PixelFormat.Format32bppArgb))
        using (var g = Graphics.FromImage(bmp))
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;

            // Base pastel blush pink fill
            Color edgePink = isCover ? Color.FromArgb(245, 184, 215) : Color.FromArgb(251, 224, 238);
            Color midPink  = isCover ? Color.FromArgb(252, 222, 237) : Color.FromArgb(253, 240, 247);
            g.Clear(edgePink);

            // Radial luminous studio glow in upper-center
            using (var path = new GraphicsPath())
            {
                path.AddEllipse(-280, -340, w + 560, h + 340);
                using (var pgb = new PathGradientBrush(path))
                {
                    pgb.CenterPoint = new PointF(w * 0.52f, h * 0.36f);
                    pgb.CenterColor = Color.FromArgb(255, 255, 255);
                    pgb.SurroundColors = new Color[] { edgePink };
                    g.FillRectangle(pgb, 0, 0, w, h);
                }
            }

            // Secondary warm blush glow on left/right corners
            using (var lgb = new LinearGradientBrush(
                new Point(0, 0), new Point(w, 0),
                Color.FromArgb(isCover ? 90 : 45, 243, 166, 204),
                Color.FromArgb(isCover ? 75 : 35, 243, 166, 204)))
            {
                var blend = new ColorBlend(3);
                blend.Colors = new Color[] {
                    Color.FromArgb(isCover ? 110 : 50, 234, 72, 142),
                    Color.FromArgb(0, 255, 255, 255),
                    Color.FromArgb(isCover ? 95 : 45, 234, 72, 142)
                };
                blend.Positions = new float[] { 0.0f, 0.5f, 1.0f };
                lgb.InterpolationColors = blend;
                g.FillRectangle(lgb, 0, 0, w, h);
            }

            // Concentric translucent ripple rings on cover (matching the pin's opening animation)
            if (isCover)
            {
                float rcx = w * 0.72f;
                float rcy = h * 0.48f;
                int[] radii = new int[] { 240, 360, 490, 640 };
                int[] alphas = new int[] { 48, 34, 22, 14 };
                for (int i = 0; i < radii.Length; i++)
                {
                    using (var pen = new Pen(Color.FromArgb(alphas[i], 234, 72, 142), 2.5f))
                    {
                        g.DrawEllipse(pen, rcx - radii[i], rcy - radii[i], radii[i] * 2, radii[i] * 2);
                    }
                }
            }

            // Studio cool-taupe/silver floor horizon gradient at bottom (ultra-soft diffused mist)
            int horizonY = isCover ? (int)(h * 0.68) : (int)(h * 0.80);
            int floorH = h - horizonY;
            using (var floorBrush = new LinearGradientBrush(
                new Point(0, horizonY), new Point(0, h),
                Color.FromArgb(0, 255, 255, 255),
                Color.FromArgb(isCover ? 205 : 80, 152, 144, 148)))
            {
                var cblend = new ColorBlend(4);
                cblend.Colors = new Color[] {
                    Color.FromArgb(0, 255, 255, 255),
                    Color.FromArgb(isCover ? 145 : 70, 255, 255, 255),
                    Color.FromArgb(isCover ? 115 : 40, 206, 198, 202),
                    Color.FromArgb(isCover ? 205 : 85, 152, 144, 148)
                };
                cblend.Positions = new float[] { 0.0f, 0.28f, 0.55f, 1.0f };
                floorBrush.InterpolationColors = cblend;
                g.FillRectangle(floorBrush, 0, horizonY, w, floorH);
            }

            bmp.Save(dstPath, ImageFormat.Png);
        }
    }

    public static void RenderBrandMark(string dstPath)
    {
        int w = 420, h = 240;
        using (var bmp = new Bitmap(w, h, PixelFormat.Format32bppArgb))
        using (var g = Graphics.FromImage(bmp))
        {
            g.SmoothingMode = SmoothingMode.HighQuality;
            g.Clear(Color.Transparent);

            Color hotPink = Color.FromArgb(234, 72, 142);
            using (var pinkBrush = new SolidBrush(hotPink))
            {
                // 6-dot triangle (1-2-3 rows)
                float d = 32f;
                float gap = 38f;
                float cx = 86f;
                float topY = 78f;
                // Row 1 (1 dot)
                g.FillEllipse(pinkBrush, cx - d / 2f, topY, d, d);
                // Row 2 (2 dots)
                g.FillEllipse(pinkBrush, cx - gap / 2f - d / 2f, topY + gap * 0.88f, d, d);
                g.FillEllipse(pinkBrush, cx + gap / 2f - d / 2f, topY + gap * 0.88f, d, d);
                // Row 3 (3 dots)
                g.FillEllipse(pinkBrush, cx - gap - d / 2f, topY + gap * 1.76f, d, d);
                g.FillEllipse(pinkBrush, cx - d / 2f, topY + gap * 1.76f, d, d);
                g.FillEllipse(pinkBrush, cx + gap - d / 2f, topY + gap * 1.76f, d, d);
            }

            // Twin thick black diagonal pill bars (\ \)
            using (var blackPen = new Pen(Color.FromArgb(17, 17, 17), 30f))
            {
                blackPen.StartCap = LineCap.Round;
                blackPen.EndCap = LineCap.Round;
                g.DrawLine(blackPen, 195f, 58f, 278f, 184f);
                g.DrawLine(blackPen, 260f, 58f, 343f, 184f);
            }

            bmp.Save(dstPath, ImageFormat.Png);
        }
    }
}
"@

Add-Type -TypeDefinition $csharp -ReferencedAssemblies System.Drawing

$srcMic = "C:\Users\ikram\.gemini\antigravity\brain\f4a880c8-f2af-4c7a-8aa5-b592aaba8453\hero_mic_1797433760070.jpg"
$dstMic = Join-Path $assetsDir "hero_mic.png"
[AssetRenderer]::MakeScallopedMicPng($srcMic, $dstMic)
[AssetRenderer]::RenderStudioBackground((Join-Path $assetsDir "bg_cover.png"), $true)
[AssetRenderer]::RenderStudioBackground((Join-Path $assetsDir "bg_content.png"), $false)
[AssetRenderer]::RenderBrandMark((Join-Path $assetsDir "brand_mark.png"))

Write-Output "Assets created successfully in $assetsDir"
