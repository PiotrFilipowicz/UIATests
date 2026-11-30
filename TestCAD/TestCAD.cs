using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;

using UiaAdapter.ComRuntime;

public static class TestCAD {

    [STAThread]
    public static void Main(string[] args) {
        TestRunner(true);
        TestRunner(false);
    }

    public static void TestRunner(bool isStatic) {
        string suffix = isStatic ? " [Static]" : " [LateInvoke]";
        Tests.ExecuteTest($"AutoCAD{suffix}", () => Adapter.AutoCAD.AutoCADTests.RunTest(isStatic), $"AutoCAD{suffix}");
    }
}


// =========================================================================
// 6. ADVANCED AUTOCAD TESTS
// =========================================================================
namespace Adapter.AutoCAD {
    using AutoCAD;
    public static class AutoCADTests {
        public static void RunTest(bool isStatic) {
            var app = new AcadApplication();
            Console.Write("Started... ");
            app.ComBehavior?.InvokeType = isStatic ? InvokeMode.Static : InvokeMode.Late;
            app.Visible = false;

            string tempDwg = Path.Combine(Path.GetTempPath(), $"UiaTest_AutoCAD_{Guid.NewGuid():N}.dwg");
            AutoCAD.AcadDocument? doc = null;

            try {
                if (string.IsNullOrEmpty(app.Version)) {
                    throw new Exception("AutoCAD application version metadata is unavailable.");
                }

                doc = app.Documents.Add();
                AcadModelSpace ms = doc.ModelSpace;

                // 1. System Variables & SummaryInfo
                doc.SetVariable("LUNITS", 2);
                if ((short)(doc.GetVariable("LUNITS")) != 2) {
                    throw new Exception("AutoCAD SetVariable/GetVariable for LUNITS failed.");
                }
                doc.SummaryInfo.Author = "UiaAdapter .NET 10";
                doc.SummaryInfo.Title = "Extended AutoCAD COM Integration Test";

                // 2. Layers & Colors
                AcadLayer layerGeo = doc.Layers.Add("UIA_GEOMETRY");
                layerGeo.color = AcColor.acCyan;

                AcadLayer layerAnnot = doc.Layers.Add("UIA_ANNOTATIONS");
                layerAnnot.color = AcColor.acYellow;

                doc.ActiveLayer = layerGeo;

                int foundLayers = 0;
                foreach (AcadLayer layer in doc.Layers) {
                    if (layer.Name == "UIA_GEOMETRY" || layer.Name == "UIA_ANNOTATIONS") {
                        foundLayers++;
                    }
                }
                if (foundLayers != 2) {
                    throw new Exception($"Expected 2 custom AutoCAD layers, found {foundLayers}.");
                }

                // 3. 2D Geometry in ModelSpace (SAFEARRAY(VT_R8) coordinates)
                AcadLine line = ms.AddLine(new double[] { 0, 0, 0 }, new double[] { 100, 50, 0 });
                double expectedLen = Math.Sqrt(100 * 100 + 50 * 50);
                if (Math.Abs(line.Length - expectedLen) > 0.001) {
                    throw new Exception($"AcadLine.Length mismatch. Expected {expectedLen}, got {line.Length}.");
                }

                AcadCircle circle = ms.AddCircle(new double[] { 50, 25, 0 }, 25.0);
                if (Math.Abs(circle.Area - (Math.PI * 25.0 * 25.0)) > 0.01) {
                    throw new Exception("AcadCircle.Area calculation mismatch.");
                }

                AcadArc arc = ms.AddArc(new double[] { 0, 0, 0 }, 30.0, 0.0, Math.PI / 2.0);
                if (Math.Abs(arc.ArcLength - (15.0 * Math.PI)) > 0.01) {
                    throw new Exception("AcadArc.ArcLength mismatch.");
                }

                AcadLWPolyline pline = ms.AddLightWeightPolyline(new double[] { 0, 0, 100, 0, 100, 50, 0, 50 });
                pline.Closed = true;
                if (Math.Abs(pline.Area - 5000.0) > 0.01) {
                    throw new Exception($"AcadLWPolyline.Area expected 5000.0, got {pline.Area}.");
                }

                // 4. 3D Solids & Boolean Subtraction
                Test3DSolidsAndBoolean(ms);

                // 5. Blocks, Attributes & BlockReference
                TestBlocksAndAttributes(doc, ms);

                // 6. Annotations: MText, Aligned Dimension & Associative Hatch
                doc.ActiveLayer = layerAnnot;
                TestAnnotationsAndHatch(ms, pline);

                // 7. Entity Transformations (Copy, Move, Rotate)
                TestEntityTransformations(line);

                // 8. SelectionSets & Entity Enumeration
                //???
                //TestSelectionSets(doc);

                // 9. Advanced COM: ByRef GetBoundingBox, IntersectWith, XData, Explode, Offset, 64-bit ObjectID, Spline, PaperSpace, ByRef scalars & Resolve()
                TestAdvancedAutoCADFeatures(doc, ms, line, circle, pline);

                // 10. Save & Close DWG
                doc.Regen(AcRegenType.acAllViewports);
                doc.SaveAs(tempDwg);
                if (!File.Exists(tempDwg)) {
                    throw new Exception("AutoCAD Document.SaveAs did not create the DWG file.");
                }
            }
            finally {
                if (doc != null) {
                    try { doc.Close(SaveChanges: false); }
                    catch { }
                }
                Console.Write("Quit... ");
                TestLog.Measure("Application.Quit", () => app.Quit());
                if (File.Exists(tempDwg))
                    File.Delete(tempDwg);
                string bakFile = Path.ChangeExtension(tempDwg, ".bak");
                if (File.Exists(bakFile))
                    File.Delete(bakFile);
            }
        }

        private static void Test3DSolidsAndBoolean(AcadModelSpace ms) {
            Acad3DSolid box = ms.AddBox(new double[] { 150, 50, 10 }, 40.0, 40.0, 20.0);
            Acad3DSolid cyl = ms.AddCylinder(new double[] { 150, 50, 10 }, 10.0, 30.0);

            box.Boolean(AcBooleanType.acSubtraction, cyl);
            double vol = box.Volume;
            if (vol <= 0 || vol >= 32000.0) {
                throw new Exception($"3D Solid boolean subtraction produced unexpected volume: {vol}.");
            }
        }

        private static void TestBlocksAndAttributes(AcadDocument doc, AcadModelSpace ms) {
            AcadBlock blockDef = doc.Blocks.Add(new double[] { 0, 0, 0 }, "UIA_MARKER_BLOCK");
            blockDef.AddCircle(new double[] { 0, 0, 0 }, 5.0);
            blockDef.AddAttribute(
                Height: 2.5,
                Mode: AcAttributeMode.acAttributeModeVerify,
                Prompt: "Tag ID",
                InsertionPoint: new double[] { 7, 0, 0 },
                Tag: "TAG_ID",
                Value: "NODE-01"
            );

            AcadBlockReference blockRef = ms.InsertBlock(
                InsertionPoint: new double[] { 200, 20, 0 },
                Name: "UIA_MARKER_BLOCK",
                Xscale: 1.0, Yscale: 1.0, Zscale: 1.0,
                Rotation: 0.0
            );

            if (!blockRef.HasAttributes) {
                throw new Exception("Inserted AcadBlockReference reports HasAttributes == false.");
            }

            object[] attrs = (object[])blockRef.GetAttributes();
            if (attrs.Length != 1) {
                throw new Exception($"Expected 1 attribute on block reference, found {attrs.Length}.");
            }
        }

        private static void TestAnnotationsAndHatch(AcadModelSpace ms, AcadLWPolyline boundary) {
            AcadMText mtext = ms.AddMText(new double[] { 10, 70, 0 }, 80.0, "UiaAdapter .NET 10\\PAutoCAD COM Test");
            if (string.IsNullOrEmpty(mtext.TextString)) {
                throw new Exception("AcadMText.TextString is empty.");
            }

            AcadDimAligned dim = ms.AddDimAligned(
                ExtLine1Point: new double[] { 0, 0, 0 },
                ExtLine2Point: new double[] { 100, 0, 0 },
                TextPosition: new double[] { 50, -15, 0 }
            );
            if (Math.Abs(dim.Measurement - 100.0) > 0.01) {
                throw new Exception($"AcadDimAligned.Measurement expected 100.0, got {dim.Measurement}.");
            }

            AcadHatch hatch = ms.AddHatch((int)AcPatternType.acHatchPatternTypePreDefined, "ANSI31", true);
            hatch.AppendOuterLoop(new object[] { boundary });
            hatch.Evaluate();
            if (hatch.Area <= 0) {
                throw new Exception("AcadHatch.Area must be positive after Evaluate().");
            }
        }

        private static void TestEntityTransformations(AcadLine sourceLine) {
            var copy = sourceLine.Copy();
            AcadLine? copied = copy.As<AcadLine>();
            copied.Move(new double[] { 0, 0, 0 }, new double[] { 0, 20, 0 });
            copied.Rotate(new double[] { 0, 20, 0 }, Math.PI / 4.0);

            if (copied.StartPoint is not double[] startPt || startPt.Length != 3 ||
                Math.Abs(startPt[1] - 20.0) > 0.001) {
                throw new Exception("AcadLine transformation (Copy/Move/Rotate) produced unexpected StartPoint.");
            }
        }

        private static void TestSelectionSets(AcadDocument doc) {
            try { doc.SelectionSets.Item("UIA_ALL_ENTITIES").Delete(); }
            catch { }
            AcadSelectionSet sset = doc.SelectionSets.Add("UIA_ALL_ENTITIES");
            try {
                sset.Select(AcSelect.acSelectionSetAll);
                if (sset.Count < 6) {
                    throw new Exception($"Expected at least 6 entities in SelectionSet, found {sset.Count}.");
                }

                int iterated = 0;
                foreach (AcadEntity ent in sset) {
                    if (!string.IsNullOrEmpty(ent.EntityName)) {
                        iterated++;
                    }
                }

                if (iterated != sset.Count) {
                    throw new Exception("SelectionSet enumeration count mismatch.");
                }
            }
            finally {
                sset.Delete();
            }
        }

        private static void TestAdvancedAutoCADFeatures(AcadDocument doc, AcadModelSpace ms, AcadLine line, AcadCircle circle, AcadLWPolyline pline) {
            // 1. GetBoundingBox (ByRef SAFEARRAY(VT_R8) outputs)
            line.GetBoundingBox(out object minPt, out object maxPt);
            if (minPt is not double[] minArr || minArr.Length != 3 ||
                maxPt is not double[] maxArr || maxArr.Length != 3 ||
                maxArr[0] < minArr[0]) {
                throw new Exception("AutoCAD GetBoundingBox (ByRef SAFEARRAY) failed.");
            }

            // 2. IntersectWith
            AcadLine crossLine = ms.AddLine(new double[] { 0, 50, 0 }, new double[] { 100, 0, 0 });
            var interRaw = line.IntersectWith(crossLine, AcExtendOption.acExtendNone);
            if (interRaw is not double[] interPts || interPts.Length != 3) {
                throw new Exception("AutoCAD IntersectWith did not return 1 intersection point (3 doubles).");
            }

            // 3. XData (SAFEARRAY(VT_I2) + SAFEARRAY(VT_VARIANT) + ByRef outputs)
            doc.RegisteredApplications.Add("UIA_APP");
            short[] xTypes = { 1001, 1000, 1040 };
            object[] xVals = { "UIA_APP", "MetadataPayload", 99.5 };
            circle.SetXData(xTypes, xVals);

            circle.GetXData("UIA_APP", out object outTypesRaw, out object outValsRaw);
            if (outTypesRaw is not short[] outTypes || outTypes.Length != 3 ||
                outValsRaw is not object[] outVals || Math.Abs(Convert.ToDouble(outVals[2]) - 99.5) > 0.001) {
                throw new Exception("AutoCAD SetXData/GetXData round-trip failed.");
            }

            // 4. Explode & Offset (SAFEARRAY(VT_DISPATCH))
            var exploded = pline.Explode() as object[];
            if (exploded == null || exploded.Length != 4) {
                throw new Exception($"AutoCAD LWPolyline.Explode expected 4 segments, got {exploded?.Length}.");
            }

            var offsets = circle.Offset(5.0) as object[];
            if (offsets == null || offsets.Length != 1 || (offsets[0] as AcadCircle)?.Radius < 29.9) {
                throw new Exception("AutoCAD Circle.Offset failed.");
            }

            // 5. HandleToObject & 64-bit ObjectID -> ObjectIdToObject
            var byHandle = doc.HandleToObject(circle.Handle).As<AcadCircle>();
            var byId = doc.ObjectIdToObject(circle.ObjectID).As<AcadCircle>();
            if (Math.Abs(byHandle.Radius - 25.0) > 0.001 || Math.Abs(byId.Radius - 25.0) > 0.001) {
                throw new Exception("AutoCAD HandleToObject / ObjectIdToObject failed.");
            }

            // 6. Spline & PaperSpace PViewport
            AcadSpline spline = ms.AddSpline(
                new double[] { 0, 0, 0, 10, 20, 0, 30, 10, 0, 50, 30, 0 },
                new double[] { 1, 0, 0 },
                new double[] { 1, 0, 0 }
            );
            if (spline.NumberOfControlPoints < 4) {
                throw new Exception("AutoCAD AddSpline failed.");
            }

            AcadLayout layout = doc.Layouts.Add("UIA_PRINT_LAYOUT");
            doc.ActiveLayout = layout;
            AcadPViewport vp = doc.PaperSpace.AddPViewport(new double[] { 100, 100, 0 }, 150.0, 100.0);
            vp.Display(true);

            // 7. ByRef out double (VT_BYREF | VT_R8): SetWidth / GetWidth & GetPaperSize
            pline.SetWidth(0, 1.5, 3.0);
            pline.GetWidth(0, out double startW, out double endW);
            if (Math.Abs(startW - 1.5) > 0.001 || Math.Abs(endW - 3.0) > 0.001) {
                throw new Exception($"AcadLWPolyline.GetWidth (out double) failed: {startW}, {endW}.");
            }

            layout.GetPaperSize(out double paperW, out double paperH);
            if (paperW <= 0 || paperH <= 0) {
                throw new Exception("AcadLayout.GetPaperSize (out double) failed.");
            }

            // 8. Coordinates (SAFEARRAY(VT_R8)) & ArrayPolar (SAFEARRAY(VT_DISPATCH))
            double[] coords = (double[])pline.Coordinates;
            if (coords.Length != 8) {
                throw new Exception($"AcadLWPolyline.Coordinates expected 8 doubles, got {coords.Length}.");
            }

            object polarRaw = circle.ArrayPolar(4, Math.PI, new double[] { 0, 0, 0 });
            if (polarRaw is not object[] polarItems || polarItems.Length != 3) {
                throw new Exception("AcadCircle.ArrayPolar did not return 3 arrayed entities.");
            }

            // 9. Empty SAFEARRAY (non-intersecting IntersectWith)
            AcadLine farLine = ms.AddLine(new double[] { 1000, 1000, 0 }, new double[] { 1100, 1100, 0 });
            var emptyInter = line.IntersectWith(farLine, AcExtendOption.acExtendNone);
            if (emptyInter is not double[] emptyPts || emptyPts.Length != 0) {
                throw new Exception("AutoCAD non-intersecting IntersectWith did not return an empty double[].");
            }

            // 10. SelectionSet with DXF filter (optional SAFEARRAY(VT_I2) + SAFEARRAY(VT_VARIANT))
            try { doc.SelectionSets.Item("UIA_FILTERED_CIRCLES").Delete(); }
            catch { }
            //??
            AcadSelectionSet filteredSet = doc.SelectionSets.Add("UIA_FILTERED_CIRCLES");
            try {
                short[] filterType = { 0 };
                //1. * *Same liczby całkowite(`allInts`)**(`int`, `short`, `byte`, `long`, `Enum`, itd.) → zamienia na `SAFEARRAY(VT_I4)`.
                //2. * *Same łańcuchy(`allStrings`) * * → zamienia na `SAFEARRAY(VT_BSTR)`.
                //3. * *Same obiekty COM(`allDispatches`)** → zamienia na `SAFEARRAY(VT_DISPATCH)`.
                //4. * *We wszytkich innych przypadkach powstaje SAFEARRAY(VT_VARIANT)
                // FilterData accepts SAFEARRAY(VT_VARIANT)
                filteredSet.Select(AcSelect.acSelectionSetAll, FilterType: filterType, FilterData: new ComVariantArray("CIRCLE"));
                if (filteredSet.Count < 1) {
                    throw new Exception("Filtered SelectionSet for CIRCLE returned 0 items.");
                }
            }
            finally {
                filteredSet.Delete();
            }

            // 11. AcadXRecord (SAFEARRAY(VT_I2) + SAFEARRAY(VT_VARIANT) + Unicode BSTR + ByRef)
            AcadXRecord xrec = doc.Dictionaries.Add("UIA_DICT").AddXRecord("UIA_REC");
            string unicodePayload = "Zażółć gęślą jaźń 🚀";
            xrec.SetXRecordData(new short[] { 1, 40, 70 }, new object[] { unicodePayload, 123.456, (short)42 });
            xrec.GetXRecordData(out object xrTypesRaw, out object xrValsRaw);
            if (xrTypesRaw is not short[] xrTypes || xrTypes.Length != 3 ||
                xrValsRaw is not object[] xrVals || Convert.ToString(xrVals[0]) != unicodePayload ||
                Math.Abs(Convert.ToDouble(xrVals[1]) - 123.456) > 0.001 || Convert.ToInt16(xrVals[2]) != 42) {
                throw new Exception("AcadXRecord SetXRecordData/GetXRecordData failed.");
            }

            // 12. Polymorphic Resolve() across ModelSpace entities
            int resolvedLines = 0, resolvedCircles = 0;
            foreach (var ent in ms) {
                switch (ent.Resolve()) {
                    case AXDBLib.AcadLine: // AcadLine is defined in AXDBLib and additionally in AutoCAD
                        resolvedLines++;
                        break;
                    case AXDBLib.AcadCircle: // AcadCircle is defined in AXDBLib and additionally in AutoCAD
                        resolvedCircles++;
                        break;
                }
            }
            if (resolvedLines == 0 || resolvedCircles == 0) {
                throw new Exception("Polymorphic ent.Resolve() in ModelSpace failed.");
            }
        }
    }
}
