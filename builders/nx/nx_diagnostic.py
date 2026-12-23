"""Find out which NX Open calls work in this NX. Run once with Alt+F8 (Journal > Play); it takes about five minutes.

It makes scratch parts, never opens or changes yours, and writes one file beside itself: nx_diagnostic.json.
The scratch parts are closed without saving. The STEP export reads a saved part, so one small block is saved in a new
folder of this script's own under the system's temporary folder, and that folder is removed at the end if nothing holds it.
The report holds API names, numbers, and NX's error texts with every path and account name taken out.
"""
import getpass
import importlib
import inspect
import json
import locale
import math
import os
from pathlib import Path
import re
import shutil
import socket
import subprocess
import tempfile
import time

PROBE_VERSION = 2
TOTAL_SECONDS = 270.0
STEP_WAIT_SECONDS = 25.0

TYPES = (
    'StepCreator', 'StepCreator.ExportAsOption', 'StepCreator.ExportFromOption', 'ObjectSelector.Scope',
    'Sketch', 'Sketch.PlaneOption', 'Sketch.ConstraintType', 'Sketch.DimensionOption', 'Sketch.AssocType',
    'SketchCollection', 'SketchInPlaceBuilder', 'SimpleSketchInPlaceBuilder',
    'Features.HolePackageBuilder', 'Features.HoleFeatureBuilder', 'Features.ShellBuilder',
    'Features.SheetMetal.SheetmetalManager', 'Features.SheetMetal.TabFeatureBuilder',
    'Features.SheetMetal.FlangeBuilder', 'Features.SheetMetal.ContourFlangeBuilder',
    'Features.SheetMetal.HemFlangeBuilder', 'Features.SheetMetal.BendBuilder',
    'Features.SheetMetal.FlatPatternBuilder', 'Preferences.PartSheetmetal',
    'Positioning.Constraint', 'Positioning.Constraint.Type', 'Positioning.ComponentConstraint',
    'Positioning.ConstraintReference', 'Positioning.ComponentPositioner', 'Assemblies.Component',
    'Assemblies.ComponentAssembly', 'Assemblies.ComponentPatternBuilder', 'Features.ThreadBuilder',
    'Features.PatternFeatureBuilder', 'GeometricUtilities.PatternDefinition', 'Features.ExtrudeBuilder',
    'Features.EdgeBlendBuilder', 'Features.ChamferBuilder', 'Features.MirrorBodyBuilder',
    'Features.ExtractFaceBuilder', 'Features.FeatureCollection', 'Face', 'Edge', 'Body', 'MeasureManager',
    'Layer.LayerManager', 'Layer.State', 'DisplayModification',
)
FACTORIES = (
    'Features.CreateHolePackageBuilder', 'Features.CreateHoleFeatureBuilder', 'Features.CreateShellBuilder',
    'Features.CreateThreadBuilder', 'Features.CreatePatternFeatureBuilder', 'Features.CreateExtrudeBuilder',
    'Features.CreateEdgeBlendBuilder', 'Features.CreateChamferBuilder',
    'Features.SheetmetalManager.CreateTabFeatureBuilder', 'Features.SheetmetalManager.CreateFlangeBuilder',
    'Features.SheetmetalManager.CreateContourFlangeBuilder', 'Features.SheetmetalManager.CreateHemFlangeBuilder',
    'Features.SheetmetalManager.CreateBendBuilder', 'Features.SheetmetalManager.CreateFlatPatternBuilder',
    'ComponentAssembly.CreateComponentPatternBuilder', 'Sketches.CreateSketchInPlaceBuilder2',
    'Sketches.CreateLinearDimensionBuilder',
)
# Requested sketch planes: name -> (origin, horizontal axis, vertical axis, normal).
PLANES = {
    'XY': ((0, 0, 0), (1, 0, 0), (0, 1, 0), (0, 0, 1)),
    'XY offset 15': ((0, 0, 15), (1, 0, 0), (0, 1, 0), (0, 0, 1)),
    'XZ': ((0, 0, 0), (1, 0, 0), (0, 0, -1), (0, 1, 0)),
    'YZ': ((0, 0, 0), (0, 1, 0), (0, 0, 1), (1, 0, 0)),
}


# Bare words that name nobody. An account called one of these is not taken out of NX's own words.
ORDINARY = frozenset('admin administrator body computer desktop edge engineer face file laptop layer log nx object office owner part '
                     'plane sheet sketch solid step test user windows work workstation'.split())
SITE = re.compile(r'(?i)licen[cs]|sold.?to|compan|author|organi[sz]ation|serial|\bhost|server|port\s*[:=@]|\b\d+\.\d+\.\d+\.\d+\b')


def private_words():
    """Account, machine, and home-folder names to take out of every text."""
    words = set()
    for read in (getpass.getuser, socket.gethostname, lambda: Path.home().name,
                 lambda: os.environ.get('USERNAME'), lambda: os.environ.get('COMPUTERNAME'),
                 lambda: os.environ.get('USERDOMAIN'), lambda: os.environ.get('USERPROFILE', '').replace('\\', '/').split('/')[-1]):
        try:
            word = read()
        except Exception:
            continue
        if word:
            words.add(str(word))
            words.update(part for part in re.split(r'[^A-Za-z0-9]+', str(word)) if len(part) >= 3)
    return sorted((w for w in words if w.lower() not in ORDINARY), key=len, reverse=True)


def clean(text, words=None):
    """NX's words without a path, an account name, or a character outside plain ASCII."""
    text = str(text).replace('\r', ' ').replace('\n', ' ')
    if SITE.search(text):
        return '<text about the license or the site left out>'
    # A path can hold spaces, so everything from a drive, share, or slash up to a quote or the end goes.
    text = re.sub(r'(?:[A-Za-z]:[\\/]|\\\\|/(?=[A-Za-z0-9_.~])|~[\\/])[^"\'<>|]*', '<path>', text)
    text = re.sub(r'\S*[\\/]\S*', '<path>', text)
    text = re.sub(r'\S+@\S+', '<mail>', text)
    text = re.sub(r'[^\s\\/]{1,8}~\d+\S*', '<name>', text)
    for word in private_words() if words is None else words:
        text = re.sub('(?i)(?<![A-Za-z0-9])' + re.escape(word) + '(?![A-Za-z0-9])', '<name>', text)
    return re.sub(r'[^ -~]', '?', text)[:300]


def signature(value):
    """Parameter names only; defaults and annotations could hold private data."""
    try:
        return '(' + ', '.join(p.name for p in inspect.signature(value).parameters.values()
                               if re.fullmatch(r'[A-Za-z_]\w*', p.name)) + ')'
    except Exception:
        # NX's own functions state their overloads in the documentation text.
        name = str(getattr(value, '__name__', '') or '')
        lines = [line.strip() for line in str(getattr(value, '__doc__', None) or '').splitlines()]
        found = [line for line in lines if 'ignature' in line or name and line.startswith(name + '(')]
        return clean(' | '.join(found[:4]), ())


def members(obj):
    try:
        return [n for n in dir(obj) if re.fullmatch(r'[A-Za-z]\w*', n)]
    except Exception:
        return []


def resolve(root, path):
    for member in path.split('.'):
        root = getattr(root, member)
    return root


def numbers(value):
    """Plain numbers from a number, a point, a vector, or a matrix. Never the text of an NX object."""
    if isinstance(value, bool) or value is None:
        return value
    if isinstance(value, (int, float)):
        return round(value, 6) if math.isfinite(value) else None
    if isinstance(value, (tuple, list)):
        return [numbers(v) for v in value[:32] if not isinstance(v, (tuple, list))]
    for names in (('Xx', 'Xy', 'Xz', 'Yx', 'Yy', 'Yz', 'Zx', 'Zy', 'Zz'), ('X', 'Y', 'Z')):
        if all(hasattr(value, n) for n in names):
            parts = [getattr(value, n) for n in names]
            if all(isinstance(part, (int, float)) for part in parts):
                return [numbers(part) for part in parts]
    return None


class Trials:
    def __init__(self, seconds=TOTAL_SECONDS):
        self.words = private_words()
        self.deadline = time.monotonic() + seconds
        self.trials, self.api, self.facts = [], {}, {}
        self.save = lambda: None   # set by run(): writes the report, so a crash or a hang loses only the current way

    def error(self, exc):
        return dict(type=clean(type(exc).__name__, self.words), code=numbers(getattr(exc, 'ErrorCode', None)),
                    text=clean(exc, self.words))

    def attempt(self, area, way, operation, until=None):
        """Run one way. `operation` gets a dict to note numbers in and returns whether NX did what was asked."""
        started = time.monotonic()
        row = dict(area=area, way=way, ok=False, noted={})
        self.trials.append(row)
        if started > min(self.deadline, until or self.deadline):
            row['skipped'] = 'time limit'
            return False
        row['started'] = True
        self.save()
        try:
            row['ok'] = bool(operation(row['noted']))
        except Exception as exc:
            row['error'] = self.error(exc)
        row['seconds'] = round(time.monotonic() - started, 2)
        del row['started']
        self.save()
        return row['ok']

    def fact(self, name, operation):
        try:
            self.facts[name] = operation()
        except Exception as exc:
            self.facts[name] = dict(error=self.error(exc))
        return self.facts[name]


class NX:
    """The calls that already worked in a volunteer's NX 2512, in one place."""

    def __init__(self, nx, session):
        self.nx, self.session, self.uf, self.made = nx, session, None, 0
        try:
            self.uf = importlib.import_module('NXOpen.UF').UFSession.GetUFSession()
        except Exception:
            pass

    def point(self, p):
        return self.nx.Point3d(float(p[0]), float(p[1]), float(p[2]))

    def vector(self, v):
        return self.nx.Vector3d(float(v[0]), float(v[1]), float(v[2]))

    def new_part(self, name):
        # A new name each time: a part that would not close must not stop the next one.
        self.made += 1
        return self.session.Parts.NewDisplay('%s_%d' % (name, self.made), self.nx.Part.Units.Millimeters)

    def close(self, part):
        try:
            part.Close(self.nx.BasePart.CloseWholeTree.FalseValue, self.nx.BasePart.CloseModified.CloseModified, None)
            return True
        except Exception:
            return False

    def update(self):
        mark = self.session.SetUndoMark(self.nx.Session.MarkVisibility.Invisible, 'nxdiag')
        self.session.UpdateManager.DoUpdate(mark)

    def volume(self, part):
        """The solids' volume, read the way the fixture builder reads it."""
        units = [part.UnitCollection.FindObject(u) for u in ('SquareMilliMeter', 'CubicMilliMeter', 'Kilogram', 'MilliMeter')]
        measure = part.MeasureManager.NewMassProperties(units, 0.99, list(part.Bodies))
        try:
            return float(measure.Volume)
        finally:
            measure.Dispose()

    def direction(self, part, origin, vector):
        return part.Directions.CreateDirection(self.point(origin), self.vector(vector),
                                               self.nx.SmartObject.UpdateOption.WithinModeling)

    def lines(self, part, corners):
        return [part.Curves.CreateLine(self.point(a), self.point(b))
                for a, b in zip(corners, corners[1:] + corners[:1])]

    def block(self, part):
        """A 20 x 30 x 10 block from four model curves, the same extrude the fixture builder uses."""
        curves = self.lines(part, [(-10, -15, 0), (10, -15, 0), (10, 15, 0), (-10, 15, 0)])
        section = part.Sections.CreateSection(0.001, 0.001, 0.05)
        rule = part.ScRuleFactory.CreateRuleCurveDumb(curves)
        section.AddToSection([rule], curves[0], None, None, self.point((0, 0, 0)), self.nx.Section.Mode.Create, False)
        builder = part.Features.CreateExtrudeBuilder(None)
        try:
            builder.Section = section
            builder.Direction = self.direction(part, (0, 0, 0), (0, 0, 1))
            builder.Limits.StartExtend.Value.RightHandSide = '0'
            builder.Limits.EndExtend.Value.RightHandSide = '10'
            builder.CommitFeature()
        finally:
            builder.Destroy()
        body = list(part.Bodies)[0]
        if len(body.GetFaces()) != 6:
            raise RuntimeError('the block does not have six faces')
        return body

    def top_face(self, body):
        """The block's face at Z 10, found by its corner points."""
        for face in body.GetFaces():
            corners = [p for edge in face.GetEdges() for p in edge.GetVertices()]
            if corners and all(abs(p.Z - 10) < 1e-6 for p in corners):
                return face
        raise RuntimeError('the top face was not found')

    def rules(self, part, faces):
        collector = part.ScCollectors.CreateCollector()
        collector.ReplaceRules([part.ScRuleFactory.CreateRuleFaceDumb(faces)], False)
        return collector


# ---------------------------------------------------------------- STEP

def step_text(path, seconds):
    """The finished file's bytes. The translator is another program, so wait for its last line."""
    end = time.monotonic() + seconds
    while time.monotonic() < end:
        try:
            data = path.read_bytes()
            if b'END-ISO-10303-21;' in data:
                return data
        except OSError:
            pass
        time.sleep(0.2)
    raise RuntimeError('no finished STEP file within the time limit')


def log_lines(folder, stem, t):
    """What the translator wrote about its run: only lines about results, cleaned."""
    found = []
    for path in sorted(folder.iterdir()):
        if path.stem.split('.')[0] == stem and path.suffix.lower() in ('.log', '.lst', '.txt', '.clf'):
            try:
                text = path.read_bytes().decode(locale.getpreferredencoding(False), 'replace')
            except OSError:
                continue
            for line in text.splitlines():
                if re.search(r'(?i)error|warn|fail|layer|solid|bod(y|ies)|entit|no .*(object|geometry)|select', line):
                    line = re.sub(r'\s+', ' ', clean(line.strip(), t.words))
                    if line and line not in found:
                        found.append(line)
    return found[:25]


def step_settings(kind):
    """The translator's own settings file, where NX installs it."""
    found = []
    for variable, folder in (('STEP214UG_DIR', ''), ('STEP242UG_DIR', ''), ('STEP203UG_DIR', ''),
                             ('UGII_BASE_DIR', 'step214ug'), ('UGII_BASE_DIR', 'step242ug'),
                             ('UGII_BASE_DIR', 'step203ug'), ('UGII_BASE_DIR', 'translators')):
        base = os.environ.get(variable)
        if base:
            found += sorted((Path(base) / folder).glob('ugstep' + kind + '*.def'))
    return found[0] if found else None


# way: (standard, wait for translator, layers, settings file, what is exported)
STEP_WAYS = (
    ('as the builder does it now', 'Ap214', False, False, False, 'bodies'),
    ('wait for the translator', 'Ap214', True, False, False, 'bodies'),
    ('layers 1-256', 'Ap214', False, True, False, 'bodies'),
    ('wait, layers', 'Ap214', True, True, False, 'bodies'),
    ('wait, layers, settings file', 'Ap214', True, True, True, 'bodies'),
    ('wait, layers, entire part', 'Ap214', True, True, False, 'part'),
    ('wait, layers, settings file, entire part', 'Ap214', True, True, True, 'part'),
    ('wait, layers, from the saved file', 'Ap214', True, True, False, 'file'),
    ('wait, layers, no selection stated', 'Ap214', True, True, False, 'default'),
    ('AP242, wait, layers', 'Ap242', True, True, False, 'bodies'),
    ('AP242, wait, layers, settings file, entire part', 'Ap242', True, True, True, 'part'),
    ('AP203, wait, layers', 'Ap203', True, True, False, 'bodies'),
    ('AP203, wait, layers, settings file, entire part', 'Ap203', True, True, True, 'part'),
)


def step_trial(t, n, part, native, folder, index, way, noted):
    name, standard, wait, layers, settings, what = way
    nx, output = n.nx, folder / ('way%d.stp' % index)
    creator = n.session.DexManager.CreateStepCreator()
    try:
        noted['defaults'] = {key: numbers(getattr(creator, key, None))
                             for key in ('ProcessHoldFlag', 'FileSaveFlag', 'ColorAndLayers')}
        noted['default_layers'] = clean(getattr(creator, 'LayerMask', ''), t.words)[:40]
        creator.ExportAs = getattr(nx.StepCreator.ExportAsOption, standard)
        source = nx.StepCreator.ExportFromOption
        creator.ExportFrom = source.ExistingPart if what == 'file' else source.DisplayPart
        if settings:
            found = step_settings({'Ap214': '214', 'Ap242': '242', 'Ap203': '203'}[standard])
            noted['settings_file_found'] = found is not None
            if found is None:
                raise RuntimeError('no settings file found for this standard')
            creator.SettingsFile = str(found)
        creator.ObjectTypes.Solids = True
        if layers:
            creator.LayerMask = '1-256'
        if wait:
            creator.ProcessHoldFlag = True
        scopes = nx.ObjectSelector.Scope
        if what == 'bodies':
            creator.ExportSelectionBlock.SelectionScope = scopes.SelectedObjects
            noted['selected'] = numbers(creator.ExportSelectionBlock.SelectionComp.Add(list(part.Bodies)))
        elif what == 'part':
            creator.ExportSelectionBlock.SelectionScope = scopes.EntirePart
        creator.InputFile = str(native)
        creator.OutputFile = str(output)
        creator.FileSaveFlag = False
        creator.Commit()
    finally:
        creator.Destroy()
    try:
        data = step_text(output, min(STEP_WAIT_SECONDS, max(1.0, t.deadline - time.monotonic())))
        noted['bytes'] = len(data)
        for label, pattern in (('solids', rb'\b(?:MANIFOLD_SOLID_BREP|BREP_WITH_VOIDS)\s*\('),
                               ('faces', rb'\bADVANCED_FACE\s*\('), ('surface_models', rb'\bSHELL_BASED_SURFACE_MODEL\s*\(')):
            noted[label] = len(re.findall(pattern, data))
        return noted['solids'] == 1 and noted['faces'] == 6
    finally:
        noted['files'] = sorted(p.suffix.lower()[:5] for p in folder.iterdir() if p.name.split('.')[0] == output.stem)
        noted['log'] = log_lines(folder, output.stem, t)


def step_outside(t, native, folder, noted):
    """The translator program itself, on the saved part, with a time limit of its own."""
    base = os.environ.get('UGII_BASE_DIR')
    programs = sorted(p for kind in ('step214ug', 'step242ug') for p in (Path(base or '.') / kind).glob(kind + '.*')
                      if p.suffix.lower() in ('.exe', '.cmd', '.bat')) if base else []
    noted['program_found'] = bool(programs)
    settings = step_settings('214') if programs and programs[0].stem.lower() == 'step214ug' else step_settings('242')
    if not programs or settings is None:
        raise RuntimeError('the translator program or its settings file was not found')
    output = folder / 'outside.stp'
    done = subprocess.run([str(programs[0]), str(native), 'o=' + str(output), 'd=' + str(settings)], cwd=str(folder),
                          stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=40,
                          creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
    noted['exit'] = done.returncode
    try:
        data = step_text(output, 3.0)
        noted['solids'] = len(re.findall(rb'\b(?:MANIFOLD_SOLID_BREP|BREP_WITH_VOIDS)\s*\(', data))
        return noted['solids'] == 1
    finally:
        noted['log'] = log_lines(folder, 'outside', t)


def step_section(t, n):
    folder = Path(tempfile.mkdtemp(prefix='nxdiag'))
    part = None
    try:
        native = folder / 'block.prt'
        part = n.new_part('nxdiag_step')
        body = n.block(part)
        t.fact('step.body', lambda: dict(solid=bool(body.IsSolidBody), layer=numbers(body.Layer), hidden=bool(body.IsBlanked)))
        t.fact('step.work_layer', lambda: numbers(part.Layers.WorkLayer))
        t.fact('step.environment', lambda: {v: v in os.environ for v in (
            'UGII_BASE_DIR', 'UGII_ROOT_DIR', 'STEP203UG_DIR', 'STEP214UG_DIR', 'STEP242UG_DIR')})
        part.SaveAs(str(native)).Dispose()
        until = time.monotonic() + 150
        for index, way in enumerate(STEP_WAYS):
            t.attempt('step', way[0], lambda noted, i=index, w=way: step_trial(t, n, part, native, folder, i, w, noted), until)
        t.attempt('step', 'translator program by itself', lambda noted: step_outside(t, native, folder, noted), until)
    except Exception as exc:
        t.facts['step.setup'] = dict(error=t.error(exc))
    finally:
        try:
            if part is not None:
                n.close(part)
        finally:
            for _ in range(10):
                shutil.rmtree(folder, ignore_errors=True)
                if not folder.exists():
                    break
                time.sleep(0.5)
            t.facts['temporary_folder_removed'] = not folder.exists()


# ---------------------------------------------------------------- sketch planes

# The names of plane_ways(), in its order.
PLANE_WAYS = (
    'as the builder does it now', 'axis and origin point', 'origin from the work part', 'coordinate system too',
    'coordinate system only', 'lasting coordinate system', 'new coordinate system', 'new plane, axis, and origin point',
    'inferred plane', 'simple builder', 'simple builder, own origin', 'datum plane picked', 'older builder',
)


def matrix_of(n, frame):
    m = n.nx.Matrix3x3()
    for row, axis in zip('XYZ', frame[1:]):
        for column, value in zip('xyz', axis):
            setattr(m, row + column, float(value))
    return m


def plane_ways(n, part, frame):
    """Each way states the same plane. Returns (name, function that returns a committed sketch)."""
    nx = n.nx
    origin, horizontal, vertical, normal = frame

    def plane():
        return part.Planes.CreatePlane(n.point(origin), n.vector(normal), nx.SmartObject.UpdateOption.WithinModeling)

    def csys():
        return part.CoordinateSystems.CreateCoordinateSystem(n.point(origin), matrix_of(n, frame), True)

    def lasting_csys():
        return part.CoordinateSystems.CreateCoordinateSystem(n.point(origin), n.vector(horizontal), n.vector(vertical))

    def in_place(*settings, factory='CreateSketchInPlaceBuilder2'):
        def make():
            builder = getattr(part.Sketches, factory)(None)
            try:
                for name, value in settings:
                    setattr(builder, name, value())
                return builder.Commit()
            finally:
                builder.Destroy()
        return make

    def simple(use_origin):
        def make():
            builder = part.Sketches.CreateSimpleSketchInPlaceBuilder()
            try:
                builder.CoordinateSystem = csys()
                if use_origin:
                    builder.UseWorkPartOrigin = False
                    builder.SketchOrigin = part.Points.CreatePoint(n.point(origin))
                return builder.Commit()
            finally:
                builder.Destroy()
        return make

    def datum(attribute):
        def make():
            maker = part.Features.CreateDatumPlaneBuilder(None)
            try:
                maker.GetPlane().SetMethod(nx.PlaneTypes.MethodType.Fixed)
                maker.GetPlane().Origin = n.point(origin)
                maker.GetPlane().Normal = n.vector(normal)
                maker.GetPlane().Evaluate()
                surface = maker.CommitFeature().DatumPlane
            finally:
                maker.Destroy()
            builder = part.Sketches.CreateSketchInPlaceBuilder2(None)
            try:
                getattr(builder, attribute).Value = surface
                return builder.Commit()
            finally:
                builder.Destroy()
        return make

    options = nx.Sketch.PlaneOption
    base = (('PlaneOption', lambda: options.ExistingPlane), ('PlaneReference', plane))
    point = ('SketchOrigin', lambda: part.Points.CreatePoint(n.point(origin)))
    axis = ('AxisReference', lambda: n.direction(part, origin, horizontal))
    system = ('Csystem', csys)
    return (
        ('as the builder does it now', in_place(*base)),
        ('axis and origin point', in_place(*base, axis, point)),
        ('origin from the work part', in_place(*base, ('OriginOption', lambda: nx.OriginMethod.WorkPartOrigin))),
        ('coordinate system too', in_place(*base, system)),
        ('coordinate system only', in_place(system)),
        ('lasting coordinate system', in_place(*base, ('Csystem', lasting_csys))),
        ('new coordinate system', in_place(('PlaneOption', lambda: options.NewCsys), system)),
        ('new plane, axis, and origin point', in_place(('PlaneOption', lambda: options.NewPlane), ('PlaneReference', plane), axis, point)),
        ('inferred plane', in_place(('PlaneOption', lambda: options.Inferred), ('PlaneReference', plane), axis, point)),
        ('simple builder', simple(False)),
        ('simple builder, own origin', simple(True)),
        ('datum plane picked', datum('PlaneOrFace')),
        ('older builder', in_place(*base, axis, point, factory='CreateNewSketchInPlaceBuilder')),
    )


def sketch_frame(sketch):
    """(origin, horizontal, vertical, normal) the sketch itself states. Orientation can hold its matrix in Element."""
    holder = sketch.Orientation
    values = numbers(holder) or numbers(getattr(holder, 'Element', None))
    origin = numbers(sketch.Origin)
    if not values or not origin:
        raise RuntimeError('the sketch does not state its frame')
    return origin, values[0:3], values[3:6], values[6:9]


def frame_point(frame, u, v):
    return [frame[0][i] + u * frame[1][i] + v * frame[2][i] for i in range(3)]


def frame_curves(n, part, frame):
    line = part.Curves.CreateLine(n.point(frame_point(frame, 0, 0)), n.point(frame_point(frame, 12, 0)))
    arc = part.Curves.CreateArc(n.point(frame_point(frame, 6, 0)), n.vector(frame[1]), n.vector(frame[2]), 6.0, 0.0, math.pi)
    return [line, arc]


def on_plane(actual, wanted):
    dot = sum(a * b for a, b in zip(actual[3], wanted[3]))
    away = sum((a - b) * c for a, b, c in zip(actual[0], wanted[0], wanted[3]))
    return abs(abs(dot) - 1) < 1e-6 and abs(away) < 1e-6


def sketch_trial(n, part, frame, make, noted):
    nx = n.nx
    sketch = make()
    noted['orientation_type'] = type(sketch.Orientation).__name__ if hasattr(sketch, 'Orientation') else 'none'
    actual = sketch_frame(sketch)
    noted['origin'], noted['normal'] = actual[0], actual[3]
    noted['horizontal'] = actual[1]
    noted['plane_as_asked'] = on_plane(actual, frame)
    added, made = {}, {}
    sketch.Activate(nx.Sketch.ViewReorient.FalseValue)
    try:
        # First the curves where they are wanted, then curves on the plane the sketch states for itself.
        for label, where in (('asked', frame), ('own', actual)):
            try:
                curves = frame_curves(n, part, where)
                for curve in curves:
                    sketch.AddGeometry(curve, nx.Sketch.InferConstraintsOption.InferNoConstraints)
                added[label] = True
                made[label] = curves[0]
            except Exception as exc:
                added[label] = False
                noted['add_' + label] = numbers(getattr(exc, 'ErrorCode', None))
        sketch.Update()
    finally:
        sketch.Deactivate(nx.Sketch.ViewReorient.FalseValue, nx.Sketch.UpdateLevel.Model)
    noted['curves_added'] = added
    ends = [numbers(getattr(made.get('asked'), name, None)) for name in ('StartPoint', 'EndPoint')]
    if all(ends):
        wanted = [frame_point(frame, 0, 0), frame_point(frame, 12, 0)]
        noted['line_stayed'] = all(math.dist(a, b) < 1e-6 for a, b in zip(ends, wanted))
    return noted['plane_as_asked'] and added.get('asked', False) and noted.get('line_stayed', True)


def sketch_section(t, n):
    """Every way gets its own part, so a sketch that stays open cannot spoil the next way."""
    until = time.monotonic() + 80

    def run(noted, frame, index):
        part = n.new_part('nxdiag_sketch')
        try:
            return sketch_trial(n, part, frame, plane_ways(n, part, frame)[index][1], noted)
        finally:
            n.close(part)
    # The planes that fail today come first; XY is the control.
    for plane_name in ('XZ', 'XY offset 15', 'YZ', 'XY'):
        for index, way in enumerate(PLANE_WAYS):
            t.attempt('sketch ' + plane_name, way, lambda noted, i=index, f=PLANES[plane_name]: run(noted, f, i), until)


# ---------------------------------------------------------------- hole, shell, dimension

# The block is 6,000 mm3. A 6 mm hole through it takes 90 pi; a 2 mm shell open at the top hollows out 16 x 26 x 8.
VOLUMES = {('hole', 7): 6000 - 90 * math.pi, ('shell', 11): 6000 - 16 * 26 * 8}


def on_block(t, n, area, way, change, faces_after, until):
    """Each way gets its own fresh block, so one failure cannot spoil the next."""
    def run(noted):
        part = n.new_part('nxdiag_' + area)
        try:
            body = n.block(part)
            change(part, body, noted)
            bodies = list(part.Bodies)
            noted['faces'] = [len(b.GetFaces()) for b in bodies]
            noted['volume'] = round(n.volume(part), 3)
            wanted = VOLUMES.get((area, faces_after))
            return noted['faces'] == [faces_after] and (
                abs(noted['volume'] - wanted) < 1 if wanted else 5700 < noted['volume'] < 5900)
        finally:
            n.close(part)
    t.attempt(area, way, run, until)


def hole_ways(t, n):
    nx = n.nx

    def simple_values(builder, noted):
        """Numbers and short texts NX has set for the hole's own fields."""
        for name in members(builder):
            if re.search(r'Tol|Fit|Limit|SizeOf|TypeOf|HoleForm|^Type$', name):
                try:
                    value = getattr(builder, name)
                except Exception:
                    continue
                if isinstance(value, str):
                    noted.setdefault('texts', {})[name] = clean(value, t.words)[:40]
                elif numbers(value) is not None:
                    noted.setdefault('values', {})[name] = numbers(value)

    def package(form, tolerance, formula, through=True):
        def change(part, body, noted):
            builder = part.Features.CreateHolePackageBuilder(None)
            try:
                simple_values(builder, noted)
                kinds = nx.Features.HolePackageBuilder
                if form == 'old':
                    builder.Type = kinds.Types.GeneralHole
                elif form == 'new':
                    builder.TypeOfHole = kinds.TypesOfHole.Simple
                    builder.SizeOfHole = kinds.SizesOfHole.Custom
                if tolerance is not None:
                    builder.Tolerance = tolerance
                diameter = builder.GeneralSimpleHoleDiameter
                diameter.SetFormula('6') if formula else setattr(diameter, 'RightHandSide', '6')
                limits = kinds.HoleDepthLimitOptions
                builder.HoleDepthLimitOption = limits.ThroughBody if through else limits.Value
                if not through:
                    builder.GeneralSimpleHoleDepth.RightHandSide = '5'
                point = part.Points.CreatePoint(n.point((0, 0, 10)))
                rule = part.ScRuleFactory.CreateRuleCurveDumbFromPoints([point])
                builder.HolePosition.AddToSection([rule], point, None, None, n.point((0, 0, 10)), nx.Section.Mode.Create, False)
                builder.BooleanOperation.Type = nx.GeometricUtilities.BooleanOperation.BooleanType.Subtract
                builder.BooleanOperation.SetTargetBodies([body])
                builder.Commit()
            finally:
                builder.Destroy()
        return change

    def uf_simple(part, body, noted):
        face = n.top_face(body)
        bottom = [f for f in body.GetFaces() if all(abs(p.Z) < 1e-6 for e in f.GetEdges() for p in e.GetVertices())][0]
        owner = next(o for o in (getattr(n.uf, name, None) for name in ('ModlFeatures', 'Modeling', 'Modl', 'ModlGeneral'))
                     if hasattr(o, 'CreateSimpleHole'))
        owner.CreateSimpleHole([0.0, 0.0, 10.0], [0.0, 0.0, -1.0], '6', '10', '0', face.Tag, bottom.Tag)

    def cut(part, body, noted):
        """A circle extruded through the block and taken away: no hole feature, but the same shape."""
        arc = part.Curves.CreateArc(n.point((0, 0, 0)), n.vector((1, 0, 0)), n.vector((0, 1, 0)), 3.0, 0.0, 2 * math.pi)
        section = part.Sections.CreateSection(0.001, 0.001, 0.05)
        section.AddToSection([part.ScRuleFactory.CreateRuleCurveDumb([arc])], arc, None, None, n.point((3, 0, 0)),
                             nx.Section.Mode.Create, False)
        builder = part.Features.CreateExtrudeBuilder(None)
        try:
            builder.Section = section
            builder.Direction = n.direction(part, (0, 0, 0), (0, 0, 1))
            builder.Limits.StartExtend.Value.RightHandSide = '0'
            builder.Limits.EndExtend.Value.RightHandSide = '10'
            builder.BooleanOperation.Type = nx.GeometricUtilities.BooleanOperation.BooleanType.Subtract
            builder.BooleanOperation.SetTargetBodies([body])
            builder.CommitFeature()
        finally:
            builder.Destroy()

    return (
        ('as the builder does it now', package('old', None, True), 7),
        ('tolerance 0.001', package('old', 0.001, True), 7),
        ('tolerance 0.001, right-hand side', package('old', 0.001, False), 7),
        ('no type stated', package('none', 0.001, False), 7),
        ('new type and size', package('new', None, False), 7),
        ('new type and size, tolerance 0.001', package('new', 0.001, False), 7),
        # A blind hole has a wall and a bottom.
        ('new type and size, blind', package('new', 0.001, False, False), 8),
        ('UF simple hole', uf_simple, 7),
        ('extruded cut, for comparison', cut, 7),
    )


def shell_ways(t, n):
    def package(faces_first, setter, tolerance):
        def change(part, body, noted):
            builder = part.Features.CreateShellBuilder(None)
            try:
                noted['members'] = [m for m in members(builder) if re.search(r'Type|Body|Face|Thick|Tol|Option', m)][:40]
                if tolerance:
                    builder.Tolerance = 0.001
                steps = [lambda: setattr(builder, 'RemovedFacesCollector', n.rules(part, [n.top_face(body)])),
                         (lambda: builder.SetDefaultThickness('2')) if setter
                         else (lambda: setattr(builder.DefaultThickness, 'RightHandSide', '2'))]
                for step in steps if faces_first else reversed(steps):
                    step()
                builder.CommitFeature()
            finally:
                builder.Destroy()
        return change

    def uf_hollow(part, body, noted):
        owner = next(o for o in (getattr(n.uf, name, None) for name in ('ModlFeatures', 'Modeling', 'Modl', 'ModlGeneral'))
                     if hasattr(o, 'CreateHollow'))
        owner.CreateHollow('2', [n.top_face(body).Tag])

    return (
        ('removed faces, no type stated', package(True, False, True), 11),
        ('thickness first', package(False, False, True), 11),
        ('SetDefaultThickness', package(True, True, True), 11),
        ('no tolerance stated', package(True, False, False), 11),
        ('UF hollow', uf_hollow, 11),
    )


def dimension_trial(n, part, way, noted):
    """A 20 mm line in an XY sketch, driven to 25 mm."""
    nx = n.nx
    sketch = plane_ways(n, part, PLANES['XY'])[0][1]()
    line = part.Curves.CreateLine(n.point((0, 0, 0)), n.point((20, 0, 0)))
    sketch.Activate(nx.Sketch.ViewReorient.FalseValue)
    try:
        sketch.AddGeometry(line, nx.Sketch.InferConstraintsOption.InferNoConstraints)

        def end(kind):
            geometry = nx.Sketch.DimensionGeometry()
            geometry.Geometry = line
            geometry.AssocType = kind
            geometry.AssocValue = 0
            return geometry
        first, second = end(nx.Sketch.AssocType.StartPoint), end(nx.Sketch.AssocType.EndPoint)
        origin = n.point((10, -5, 0))
        option = nx.Sketch.DimensionOption.CreateAsDriving
        if way == 'linear builder':
            builder = part.Sketches.CreateLinearDimensionBuilder(None)
            try:
                noted['members'] = members(builder)[:60]
                zero = n.point((0, 0, 0))
                snap = nx.InferSnapType.SnapType
                builder.FirstAssociativity.SetValue(snap.Start, line, None, zero, None, None, zero)
                builder.SecondAssociativity.SetValue(snap.End, line, None, n.point((20, 0, 0)), None, None, zero)
                try:
                    builder.Driving.DrivingMethod = nx.Annotations.DrivingValueBuilder.DrivingValueMethod.Driving
                    noted['driving_method_set'] = True
                except AttributeError:
                    noted['driving_method_set'] = False
                builder.Driving.ExpressionValue.SetFormula('25')
                builder.Commit()
            finally:
                builder.Destroy()
        else:
            kind = nx.Sketch.ConstraintType.ParallelDim if way == 'parallel, expression' else nx.Sketch.ConstraintType.HorizontalDim
            if way == 'as the builder does it now':
                dimension = sketch.CreateDimension(kind, first, second, origin, option)
            else:
                expression = part.Expressions.CreateSystemExpression('20')
                arguments = [kind, first, second, origin, expression]
                dimension = sketch.CreateDimension(*arguments, *(() if way == 'expression, no option' else (option,)))
            noted['returned'] = type(dimension).__name__
            holder = getattr(dimension, 'AssociatedExpression', None) or dimension.Expression
            noted['expression_from'] = 'AssociatedExpression' if getattr(dimension, 'AssociatedExpression', None) else 'Expression'
            holder.RightHandSide = '25'
        sketch.Update()
    finally:
        sketch.Deactivate(nx.Sketch.ViewReorient.FalseValue, nx.Sketch.UpdateLevel.Model)
    # An edited expression moves the line only when the model updates.
    n.update()
    a, b = line.StartPoint, line.EndPoint
    noted['length'] = round(math.dist((a.X, a.Y, a.Z), (b.X, b.Y, b.Z)), 6)
    return abs(noted['length'] - 25) < 1e-6


def feature_section(t, n):
    until = time.monotonic() + 60
    for area, ways in (('hole', hole_ways), ('shell', shell_ways)):
        try:
            listed = ways(t, n)
        except Exception as exc:
            t.facts[area + '.setup'] = dict(error=t.error(exc))
            continue
        for way, change, faces in listed:
            on_block(t, n, area, way, change, faces, until)
    for way in ('as the builder does it now', 'expression and option', 'expression, no option', 'parallel, expression', 'linear builder'):
        def run(noted, way=way):
            part = n.new_part('nxdiag_dimension')
            try:
                return dimension_trial(n, part, way, noted)
            finally:
                n.close(part)
        t.attempt('dimension', way, run, until)


# ---------------------------------------------------------------- API names

def describe(obj):
    """Member name -> parameter names, for functions; an empty text for everything else."""
    listed = {}
    for name in members(obj)[:400]:
        try:
            value = getattr(obj, name)
        except Exception:
            listed[name] = 'unreadable'
            continue
        listed[name] = signature(value) if callable(value) and not isinstance(value, type) else ''
    return listed


def api_section(t, n):
    for path in TYPES:
        if time.monotonic() > t.deadline:
            t.api[path] = 'skipped: time limit'
            continue
        try:
            t.api[path] = describe(resolve(n.nx, path))
        except Exception:
            t.api[path] = 'missing'
    part = None
    try:
        part = n.new_part('nxdiag_api')
        for path in FACTORIES:
            if time.monotonic() > t.deadline:
                t.api['made by ' + path] = 'skipped: time limit'
                continue
            try:
                builder = resolve(part, path)(None)
            except Exception as exc:
                t.api['made by ' + path] = dict(error=t.error(exc))
                continue
            try:
                t.api['made by ' + path] = members(builder)
            finally:
                try:
                    builder.Destroy()
                except Exception:
                    pass
    except Exception as exc:
        t.facts['api.setup'] = dict(error=t.error(exc))
    finally:
        if part is not None:
            n.close(part)


def texts_in(value):
    """Every text a report holds, not the names of its fields."""
    if isinstance(value, str):
        yield value
    elif isinstance(value, dict):
        for item in value.values():
            yield from texts_in(item)
    elif isinstance(value, (list, tuple)):
        for item in value:
            yield from texts_in(item)


def leaks(value, words):
    """Whether a text that came from NX or its translator still holds a path or an account name."""
    return any(re.search(r'[A-Za-z]:[\\/]|\\|/(?:home|Users|usr|tmp|var)\b', text)
               or any(re.search('(?i)(?<![A-Za-z0-9])' + re.escape(w) + '(?![A-Za-z0-9])', text) for w in words)
               for text in texts_in(value))


def write_report(t, version, output, finished):
    report = dict(probe_version=PROBE_VERSION, nx_version=version, finished=finished,
                  facts=t.facts, trials=t.trials, api=t.api)
    text = json.dumps(report, indent=1, allow_nan=False)
    if leaks([t.facts, [(row.get('error'), row['noted']) for row in t.trials]], t.words):
        # Texts are cleaned one by one already. If one still slips through, no text is written at all.
        for row in t.trials:
            row.pop('error', None)
            row['noted'] = {k: v for k, v in row['noted'].items() if k not in ('log', 'texts', 'default_layers')}
        report = dict(probe_version=PROBE_VERSION, nx_version=version, finished=finished, texts_withheld=True,
                      trials=t.trials, api={k: v for k, v in t.api.items() if isinstance(v, str)})
        text = json.dumps(report, indent=1, allow_nan=False)
    Path(output).write_text(text + '\n', encoding='utf-8')
    return report


def run(nx, output, seconds=TOTAL_SECONDS):
    t = Trials(seconds)
    version, report = 0, None
    try:
        session = nx.Session.GetSession()
        try:
            version = numbers(session.GetEnvironment().NXMajorVersion) or 0
        except Exception:
            pass
        n = NX(nx, session)
        t.save = lambda: write_report(t, version, output, False)
        t.save()
        # STEP waits for another program, so everything that cannot hang comes before it.
        for section in (sketch_section, feature_section, step_section, api_section):
            try:
                section(t, n)
            except Exception as exc:
                t.facts[section.__name__] = dict(error=t.error(exc))
            report = write_report(t, version, output, section is api_section)
    except Exception as exc:
        t.facts['start'] = dict(error=t.error(exc))
        report = write_report(t, version, output, False)
    return report


def tell(nx, report, output):
    """One line per question in NX's own listing window."""
    window = nx.Session.GetSession().ListingWindow
    window.Open()
    areas = []
    for row in report['trials']:
        if row['area'] not in areas:
            areas.append(row['area'])
    for area in areas:
        good = [r['way'] for r in report['trials'] if r['area'] == area and r['ok']]
        window.WriteLine('%s: %s' % (area, good[0] if good else 'none of the ways worked'))
    window.WriteLine('Done. Please send us this file: %s' % output)


def main():
    try:
        nx = importlib.import_module('NXOpen')
        for module in ('Features', 'Features.SheetMetal', 'GeometricUtilities', 'Positioning', 'Assemblies',
                       'Preferences', 'Layer', 'Annotations', 'UF'):
            try:
                importlib.import_module('NXOpen.' + module)
            except Exception:
                pass
    except Exception:
        nx = None
    # Not resolve(): it fails on some network and virtual drives (WinError 1005).
    output = Path(os.path.abspath(__file__)).with_suffix('.json')
    try:
        output.write_text('{}', encoding='utf-8')
    except OSError:
        output = Path.home() / output.name
    report = run(nx, output)
    try:
        tell(nx, report, output)
    except Exception:
        pass


if __name__ == '__main__':
    main()
