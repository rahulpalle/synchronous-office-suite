"""Extract button labels and icons from the exact office build installed alongside the app."""
import base64
import io
import json
import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

directory = Path(__file__).parent / 'runtime'
metadata = json.loads((directory / 'soffice.data.js.metadata').read_text())
data = sys.stdin.buffer.read()
if len(data) != metadata['remote_package_size']:
    raise ValueError('Incorrect engine data length')
entries = {entry['filename']: entry for entry in metadata['files']}

def asset(name):
    entry = entries['/instdir/share/' + name]
    return data[entry['start']:entry['end']]

def property_value(node, name):
    return node.findtext('property[@name="' + name + '"]') or ''

ns = '{http://openoffice.org/2001/registry}'
labels = {}
targets = {}
palette_files = {}
for path in ['main', 'writer', 'calc', 'impress', 'draw']:
    root = ET.fromstring(asset('registry/' + path + '.xcd'))
    for node in root.iter('node'):
        command = node.get(ns + 'name', '')
        props = {p.get(ns + 'name'): p.findtext('value') for p in node.findall('prop')}
        controller = props.get('Controller') or ''
        resource = props.get('Value') or ''
        if controller.endswith(('SubToolBarController', 'ToolbarAsMenuController')):
            palette_files[props['Command']] = 'toolbar/' + resource.split(';')[0]
        elif controller.endswith('GenericPopupToolbarController') and resource.endswith('Menu'):
            palette_files[props['Command']] = 'popupmenu/' + resource[5:-4].lower()
        if not command.startswith('.uno:'):
            continue
        if (props.get('TargetURL') or '').startswith('.uno:'):
            targets[command] = props['TargetURL']
        label = props.get('TooltipLabel') or props.get('Label') or props.get('ContextLabel')
        if label and '%' not in label:
            labels.setdefault(command, label.replace('~', '').replace('...', '…'))

icons = zipfile.ZipFile(io.BytesIO(asset('config/images_colibre.zip')))
links = dict(line.split() for line in icons.read('links.txt').decode().splitlines() if len(line.split()) == 2)
available = set(icons.namelist())
tools = {}
def register(command):
    if command in tools:
        return True
    label = labels.get(command)
    if not label:
        return False
    token = command[5:].lower()
    icon = None
    for size in ['cmd/lc_', 'cmd/sc_']:
        path = size + token + '.png'
        path = links.get(path, path)
        if path in available:
            icon = base64.b64encode(icons.read(path)).decode('ascii')
            break
    # These are native popup controllers; the separate command takes the chosen value.
    target = command.removesuffix('Floater') if command in {
        '.uno:ExtrusionDirectionFloater', '.uno:ExtrusionDepthFloater',
        '.uno:FontworkAlignmentFloater', '.uno:FontworkCharacterSpacingFloater'
    } else targets.get(command, command)
    tools[command] = [label, icon, target]
    return True

# Controls that take a value from a native combobox or launch a virtual file picker
# keep their native UI. File transfers have their own workspace actions.
excluded = {'CharFontName', 'FontHeight', 'FontColor', 'Color', 'CharBackColor', 'FillColor',
            'XLineColor', 'XLineStyle', 'LineWidth', 'LineEndStyle', 'FillStyle', 'NumberFormatType',
            'SetBorderStyle', 'Spacing', 'StyleApply', 'InsertAVMedia', 'InsertObject',
            'ImportFromFile', 'ImportSlideFromFile', 'PhotoAlbumDialog', 'InsertExternalDataSource',
            'DataStreams', 'ManageXMLSource', 'DataProvider', 'Open', 'Save', 'SaveAs', 'NewDoc',
            'AddDirect', 'OpenRemote', 'RunMacro', 'MacroDialog', 'BasicIDEAppear'}
modules = {}
palettes = {}
for name in ['swriter', 'scalc', 'simpress', 'sdraw']:
    notebook = ET.fromstring(asset('config/soffice.cfg/modules/' + name + '/ui/notebookbar.ui'))
    control = notebook.find('.//object[@class="sfxlo-NotebookbarTabControl"]')
    tabs = {}
    for page in control.findall('child/object'):
        title = page.get('id', '').removesuffix(' Tab')
        if page.get('class') == 'GtkLabel' or title in ['File', 'Extension', 'Tools']:
            continue
        commands = []
        for obj in page.iter('object'):
            command = property_value(obj, 'action_name')
            if obj.get('class') not in ['GtkToolButton', 'GtkToggleToolButton']:
                continue
            if not re.fullmatch(r'\.uno:[A-Za-z0-9_.]+', command) or command[5:] in excluded:
                continue
            # These notebookbar widgets show a style gallery or list-format picker.
            # In the compact ribbon open the engine's full styles or numbering UI.
            command = {'.uno:StylesPreview': '.uno:DesignerDialog',
                       '.uno:SetOutline': '.uno:OutlineBullet'}.get(command, command)
            # These split controls require a native border preset and selection.
            # Open the full border editor for the selected table, image or object.
            if command in ('.uno:LineStyle', '.uno:FrameLineColor'):
                command = '.uno:TableDialog' if title == 'Table' else '.uno:BorderDialog'
            if command not in commands and register(command):
                commands.append(command)
        if commands:
            tabs[title] = commands
    # These native commands live in the menu and side panels in the classic layout.
    extras = {}
    if name == 'sdraw':
        extras['Insert'] = ['BasicShapes', 'SymbolShapes', 'ArrowShapes', 'FlowChartShapes', 'CalloutShapes', 'StarShapes']
        extras['Draw'] = ['SelectObject', 'Line', 'Rect', 'Ellipse', 'Text', 'LineArrowEnd', 'Connector',
                          'Freeline', 'Polygon', 'Bezier_Unfilled', 'FontworkGalleryFloater', 'InsertLayer', 'ModifyLayer']
        extras['Arrange'] = ['ObjectAlignLeft', 'AlignCenter', 'ObjectAlignRight', 'AlignUp', 'AlignMiddle',
                             'AlignDown', 'DistributeSelection', 'BringToFront', 'Forward', 'Backward',
                             'SendToBack', 'FormatGroup', 'FormatUngroup', 'MirrorHorz', 'MirrorVert',
                             'TransformDialog', 'RotateAll', 'Combine', 'Dismantle']
    if name == 'scalc':
        extras['Formulas'] = ['FunctionDialog', 'AutoSum', 'DefineName', 'AddName', 'Calculate',
                              'CalculateHard', 'DetectiveAddPred', 'DetectiveAddSucc', 'DetectiveDelAll', 'ToggleFormula']
    if name == 'simpress':
        extras['Home'] = ['InsertSlide','DuplicateSlide','DeleteSlide','PresentationLayout','LeftPaneImpress',
                          'SlideMasterPage','PresentationCurrentSlide']
        extras['Transitions'] = ['SlideChangeWindow', 'PresentationCurrentSlide']
        extras['Animations'] = ['CustomAnimation', 'AnimationEffects', 'PresentationCurrentSlide']
        if register('.uno:LeftPaneImpress'):
            tabs.setdefault('View', []).insert(0, '.uno:LeftPaneImpress')
    extras.setdefault('View', []).append('Print')
    if name == 'swriter':
        extras['Form'] = ['InsertContentControl', 'InsertPlainTextContentControl', 'InsertCheckboxContentControl',
                          'InsertDropdownContentControl', 'InsertComboBoxContentControl', 'InsertDateContentControl',
                          'InsertPictureContentControl', 'ContentControlProperties']
    if name == 'scalc':
        extras['Form'] = ['Validation']
    if name in ('swriter','scalc') and '.uno:Copy' in tabs['Home'] and register('.uno:Paste') and '.uno:Paste' not in tabs['Home']:
        tabs['Home'].insert(tabs['Home'].index('.uno:Copy') + 1, '.uno:Paste')
    extras['Home'] = ['Undo', 'Redo'] + extras.get('Home', [])
    for tab, commands in extras.items():
        tabs[tab] = list(dict.fromkeys(tabs.get(tab, []) + ['.uno:' + cmd for cmd in commands if register('.uno:' + cmd)]))
    # Use this module's real drawing-text tools, including its less common commands.
    text_bar = 'drawtextobjectbar' if name == 'swriter' else 'textobjectbar'
    toolbar = ET.fromstring(asset(f'config/soffice.cfg/modules/{name}/toolbar/{text_bar}.xml'))
    text_tools = []
    for item in toolbar:
        command = item.get('{http://www.w3.org/1999/xlink}href', '')
        if command in ('.uno:LineSpacing', '.uno:Spacing'):
            command = '.uno:ParagraphDialog'  # The dialog includes line and paragraph spacing.
        if command.startswith('.uno:') and register(command) and command not in text_tools:
            text_tools.append(command)
    if register('.uno:FormatArea'):
        text_tools.append('.uno:FormatArea')
    tabs['Text format'] = text_tools
    modules[name] = tabs
    palettes[name] = {}
    group_commands = {cmd for group in tabs.values() for cmd in group}
    if name == 'sdraw':
        group_commands.add('.uno:ConnectorToolbox')  # Also pinned to the Home ribbon.
    for group, filename in palette_files.items():
        path = f'config/soffice.cfg/modules/{name}/{filename}.xml'
        if group not in group_commands:
            continue
        if '/instdir/share/' + path not in entries:
            continue
        choices = []
        for item in ET.fromstring(asset(path)):
            cmd = item.get('{http://www.w3.org/1999/xlink}href') or item.get('{http://openoffice.org/2001/menu}id', '')
            if cmd.startswith('.uno:') and cmd not in choices and register(cmd):
                choices.append(cmd)
        if choices:
            palettes[name][group] = choices

out = directory / 'ribbon.json'
temporary = out.with_suffix('.tmp')
temporary.write_text(json.dumps({'modules': modules, 'commands': tools, 'palettes': palettes}, separators=(',', ':')))
temporary.replace(out)
print(f'Installed native command catalog with {len(tools)} labeled commands.')

# Use the ribbon's vector paths in the native command slots. Leave unmapped
# commands and localized artwork available from the packaged Sifr Dark theme.
workspace = json.loads(sys.argv[1])
vectors = {}
def ribbon_svg(glyph, size):
    path = workspace['iconPaths'][glyph]
    view_box = '-5 -5 34 34' if size == 24 else '0 0 24 24'
    return (f'<svg xmlns="http://www.w3.org/2000/svg" width="{size}" height="{size}" viewBox="{view_box}">'
            f'<path d="{path}" fill="none" stroke="#b3b3b3" stroke-width="1.65" '
            'stroke-linecap="round" stroke-linejoin="round"/></svg>')

for command, glyph in workspace['officeCommandIcons'].items():
    for prefix, size in [('sc_', 16), ('lc_', 24), ('32/', 32)]:
        vectors['cmd/' + prefix + command.lower()] = ribbon_svg(glyph, size)

# The native New button displays the current document type from the stock
# resource collection, independently of the generic command icon.
for extension, glyph in [('odt', 'doc'), ('ods', 'sheet'), ('odp', 'slide'), ('odg', 'drawing')]:
    for size in (16, 24, 32):
        vectors[f'res/{extension}_{size}_8'] = ribbon_svg(glyph, size)

# The menubar close button and modified-file state use stock resources directly.
vectors['vcl/res/closedoc'] = ribbon_svg('close', 16)
for suffix, size in [('small', 16), ('large', 24), ('extralarge', 32)]:
    vectors['res/savemodified_' + suffix] = ribbon_svg('saveModified', size)

theme = directory / 'workspace-icons.zip'
with zipfile.ZipFile(directory.parent / 'images_sifr_dark_svg.zip') as original, \
     zipfile.ZipFile(theme.with_suffix('.tmp'), 'w', zipfile.ZIP_DEFLATED) as output:
    for item in original.infolist():
        if item.filename.rsplit('.', 1)[0] in vectors:
            continue
        content = original.read(item)
        if item.filename.startswith(('cmd/', 'res/', 'vcl/res/')) and item.filename.endswith('.svg'):
            content = content.replace(b'#efefef', b'#b3b3b3')
            if item.filename.startswith('cmd/lc_') and b'viewBox="0 0 24 24"' in content:
                # Preserve the original SVG viewport and 24px slot, with the same
                # centered 17px artwork as the shared ribbon icons.
                content = re.sub(rb'(<svg\b[^>]*>)', rb'\1<g transform="translate(3.5 3.5) scale(.708333)">', content, count=1)
                content = content.replace(b'</svg>', b'</g></svg>', 1)
        if item.filename == 'links.txt':
            content = b''.join(line for line in content.splitlines(keepends=True)
                               if not line.split() or line.split()[0].decode().rsplit('.', 1)[0] not in vectors)
        output.writestr(item, content)
    for name, svg in vectors.items():
        output.writestr(name + '.svg', svg)
theme.with_suffix('.tmp').replace(theme)
