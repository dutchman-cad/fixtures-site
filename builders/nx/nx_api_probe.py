"""Execute in NX Open. Only an unsaved scratch part is modified."""
import importlib
import inspect
import json
import math
from pathlib import Path
import re

PROBE_VERSION = 1
TYPES = (
    'Features.SheetMetal.TabBuilder', 'Features.SheetMetal.TabFeatureBuilder',
    'Features.SheetMetal.FlangeBuilder', 'Features.SheetMetal.ContourFlangeBuilder',
    'Features.SheetMetal.HemFlangeBuilder', 'Features.SheetMetal.BendBuilder',
    'Features.SheetMetal.FlatPatternBuilder', 'Preferences.PartSheetmetal',
    'Positioning.Constraint', 'Positioning.Constraint.Type',
    'Positioning.ComponentConstraint', 'Positioning.ConstraintReference',
    'Positioning.ComponentPositioner', 'Assemblies.Component',
    'Assemblies.ComponentAssembly', 'Assemblies.ComponentPatternBuilder',
    'Features.ThreadBuilder', 'Features.PatternFeatureBuilder',
    'Features.ExtrudeBuilder', 'Face', 'Edge', 'MeasureManager', 'Measurement',
    'Measure', 'MeasureFaces', 'MeasureElement',
)
FACTORIES = (
    'Features.SheetmetalManager.CreateTabFeatureBuilder',
    'Features.SheetmetalManager.CreateFlangeBuilder',
    'Features.SheetmetalManager.CreateContourFlangeBuilder',
    'Features.SheetmetalManager.CreateHemFlangeBuilder',
    'Features.SheetmetalManager.CreateBendBuilder',
    'Features.SheetmetalManager.CreateFlatPatternBuilder',
    'Features.CreateThreadBuilder', 'Features.CreatePatternFeatureBuilder',
    'Features.CreateExtrudeBuilder',
    'ComponentAssembly.CreateComponentPatternBuilder',
)
CANDIDATES = {
    'Positioning.ComponentConstraint': ('LowerLimit', 'UpperLimit', 'SetExpression',
        'CreateConstraintReference', 'ConstraintType'),
    'Positioning.Constraint.Type': ('Fix', 'Touch', 'Concentric', 'Distance', 'Angle',
        'Parallel', 'Perpendicular', 'AlignLock', 'Center'),
    'Assemblies.Component': ('Blank', 'Unblank', 'Suppress', 'Unsuppress', 'IsSuppressed'),
    'Assemblies.ComponentAssembly': ('FixComponent', 'UnfixComponent',
        'SuppressComponents', 'UnsuppressComponents'),
    'Face': ('GetEdges',), 'Edge': ('GetLocations',),
}


def resolve(root, path):
    for member in path.split('.'):
        root = getattr(root, member)
    return root


def signature(value):
    """Keep parameter names only; defaults and annotations can contain private data."""
    try:
        sig = inspect.signature(value)
        return '(' + ', '.join(p.name for p in sig.parameters.values()
                               if re.fullmatch(r'[A-Za-z_]\w*', p.name)) + ')'
    except Exception:
        return ''


class Probe:
    def __init__(self):
        self.results = []

    def call(self, name, operation):
        try:
            value = operation()
            self.results.append(dict(name=name, exists=True,
                                     signature=signature(value), note={}))
            return value
        except Exception:
            self.results.append(dict(name=name, exists=False, signature='', note={}))
            return None

    def reflect(self, name, obj, required=()):
        names = set(required)
        try:
            names.update(n for n in dir(obj) if not n.startswith('_')
                         and re.fullmatch(r'[A-Za-z_]\w*', n))
        except Exception:
            pass
        for member in sorted(names):
            self.call(name + '.' + member, lambda m=member: getattr(obj, m))

    def numeric(self, name, value):
        """Only known numeric geometry is exported, never repr of NX objects."""
        def numbers(v):
            if isinstance(v, (tuple, list)):
                return [numbers(x) for x in v]
            if isinstance(v, (int, float)) and math.isfinite(v):
                return v
            return [float(getattr(v, c)) for c in ('X', 'Y', 'Z')]
        result = self.call(name, lambda: numbers(value))
        if result is not None:
            self.results[-1]['note'] = result


def face_probe(p, nx, session, part):
    builder = p.call('scratch.Features.CreateCylinderBuilder',
                     lambda: part.Features.CreateCylinderBuilder(None))
    feature = None
    try:
        def cylinder():
            builder.Origin = nx.Point3d(0.0, 0.0, 0.0)
            builder.Axis = nx.Vector3d(0.0, 0.0, 1.0)
            builder.Diameter.RightHandSide = '10'
            builder.Height.RightHandSide = '20'
            return builder.CommitFeature()
        feature = p.call('scratch.CylinderBuilder.CommitFeature', cylinder)
    finally:
        p.call('scratch.CylinderBuilder.Destroy', lambda: builder.Destroy())
    faces = p.call('scratch.Feature.GetFaces', lambda: feature.GetFaces()) or []
    uf = p.call('NXOpen.UF.UFSession.GetUFSession',
                lambda: importlib.import_module('NXOpen.UF').UFSession.GetUFSession())
    # Each face is tried: planar end caps must not be mistaken for the cylinder.
    for index, face in enumerate(faces or [None]):
        prefix = 'Face.' + str(index)
        data = p.call(prefix + '.UF.Modl.AskFaceData', lambda: uf.Modl.AskFaceData(face.Tag))
        if data is not None:
            for field, offset in (('type', 0), ('point', 1), ('axis', 2),
                                  ('radius', 4), ('direction', 6)):
                p.call(prefix + '.UF.Modl.AskFaceData.' + field,
                       lambda f=field, o=offset: p.numeric(prefix + '.' + f, data[o]))
        edges = p.call(prefix + '.GetEdges', lambda: face.GetEdges()) or []
        for edge in edges:
            locations = p.call(prefix + '.Edge.GetLocations', lambda: edge.GetLocations())
            if locations is not None:
                p.numeric(prefix + '.Edge.GetLocations.point', locations)
        # These are candidate bindings, not claims about their availability.
        for name, root in (('NXOpen.MeasureManager', p.call('scratch.MeasureManager', lambda: part.MeasureManager)),
                           ('Session.Measurement', p.call('Session.Measurement', lambda: session.Measurement))):
            p.reflect(name, root, ('GetFaceProperties', 'GetArcAndCurveProperties'))
            for method in ('GetFaceProperties', 'GetArcAndCurveProperties'):
                value = p.call(prefix + '.' + name + '.' + method,
                               lambda m=method, r=root: getattr(r, m)([face], 0.99, False))
                if value is not None:
                    p.numeric(prefix + '.' + name + '.' + method + '.return', value)


def reopen_extrude(p, nx, part):
    """Make a real extrude in the scratch part, then pass it back to its factory."""
    builder = p.call('scratch.Extrude.CreateExtrudeBuilder',
                     lambda: part.Features.CreateExtrudeBuilder(None))
    try:
        section = p.call('scratch.Sections.CreateSection',
                         lambda: part.Sections.CreateSection(0.001, 0.001, 0.05))
        arc = p.call('scratch.Curves.CreateArc', lambda: part.Curves.CreateArc(
            nx.Point3d(0.0, 0.0, 0.0), nx.Vector3d(1.0, 0.0, 0.0),
            nx.Vector3d(0.0, 1.0, 0.0), 2.0, 0.0, 2.0 * math.pi))
        rule = p.call('scratch.ScRuleFactory.CreateRuleCurveDumb',
                      lambda: part.ScRuleFactory.CreateRuleCurveDumb([arc]))
        p.call('scratch.Section.AddToSection', lambda: section.AddToSection(
            [rule], arc, None, None, nx.Point3d(2.0, 0.0, 0.0),
            nx.Section.Mode.Create, False))
        def commit():
            builder.Section = section
            builder.Direction = part.Directions.CreateDirection(
                nx.Point3d(0.0, 0.0, 0.0), nx.Vector3d(0.0, 0.0, 1.0),
                nx.SmartObject.UpdateOption.WithinModeling)
            builder.Limits.StartExtend.Value.RightHandSide = '0'
            builder.Limits.EndExtend.Value.RightHandSide = '5'
            return builder.CommitFeature()
        feature = p.call('scratch.ExtrudeBuilder.CommitFeature', commit)
    finally:
        p.call('scratch.ExtrudeBuilder.Destroy', lambda: builder.Destroy())
    reopened = p.call('scratch.Features.CreateExtrudeBuilder.existing',
                      lambda: part.Features.CreateExtrudeBuilder(feature) if feature is not None
                      else resolve(None, 'Feature'))
    try:
        p.reflect('scratch.ExtrudeBuilder.existing', reopened,
                  ('Section', 'Direction', 'Limits', 'BooleanOperation'))
    finally:
        p.call('scratch.ExtrudeBuilder.existing.Destroy', lambda: reopened.Destroy())


def run(nx, output):
    p = Probe()
    session = p.call('NXOpen.Session.GetSession', lambda: nx.Session.GetSession())
    part = None
    version = p.call('Session.GetEnvironment.NXMajorVersion',
                     lambda: session.GetEnvironment().NXMajorVersion)
    try:
        for path in TYPES:
            obj = p.call('NXOpen.' + path, lambda path=path: resolve(nx, path))
            p.reflect('NXOpen.' + path, obj, CANDIDATES.get(path, ()))
        part = p.call('Session.Parts.NewDisplay', lambda: session.Parts.NewDisplay(
            'nx_api_probe_scratch', nx.Part.Units.Millimeters))
        for factory in FACTORIES:
            builder = p.call('scratch.' + factory, lambda f=factory: resolve(part, f)(None))
            try:
                p.reflect('scratch.' + factory + '.builder', builder)
            finally:
                p.call('scratch.' + factory + '.Destroy', lambda: builder.Destroy())
        positioner = p.call('scratch.ComponentAssembly.Positioner',
                            lambda: part.ComponentAssembly.Positioner)
        constraint = p.call('scratch.Positioner.CreateConstraint',
                            lambda: positioner.CreateConstraint(True))
        p.reflect('scratch.ComponentConstraint', constraint,
                  CANDIDATES['Positioning.ComponentConstraint'])
        p.call('scratch.reopen_extrude', lambda: reopen_extrude(p, nx, part))
        p.call('scratch.face_probe', lambda: face_probe(p, nx, session, part))
    finally:
        if part is not None:
            p.call('scratch.Part.Close', lambda: part.Close(
                nx.BasePart.CloseWholeTree.FalseValue,
                nx.BasePart.CloseModified.CloseModified, None))
        report = dict(nx_version=version if isinstance(version, (int, float)) else 0,
                      probe_version=PROBE_VERSION, results=p.results)
        Path(output).write_text(json.dumps(report, indent=2, allow_nan=False) + '\n', encoding='utf-8')
    return report


def main():
    # Imports also fail safely outside NX; the report still explains missing APIs.
    try:
        nx = importlib.import_module('NXOpen')
        for module in ('Features', 'Features.SheetMetal', 'Positioning', 'Assemblies', 'UF'):
            try:
                importlib.import_module('NXOpen.' + module)
            except Exception:
                pass
    except Exception:
        nx = None
    run(nx, Path(__file__).with_suffix('.json'))


if __name__ == '__main__':
    main()
