"""Profile orchestration with real synthetic Overview and TOC classifiers."""

from copy import deepcopy

import pytest
from lxml import etree

from docx_table_converter import converter, profiles, validator
from docx_table_converter.constants import w_tag
from docx_table_converter.classifier import classify_table
from test_mixed_overview import mixed
from test_mixed_overview_validation import write_package
from test_overview_variants import overview, paragraph, row
from test_toc_layout import wrapper


@pytest.fixture
def make_case(tmp_path, monkeypatch):
    # Isolate profile orchestration from the already-tested cover/step
    # classifier. The Overview and TOC tables use real layout recognition.
    def classify(table):
        marker = table.get('fixture-kind')
        if marker:
            return {'kind': marker}
        return classify_table(table)

    monkeypatch.setattr(profiles, 'classify_table', classify)

    def simple(kind, title):
        table = etree.Element(w_tag('tbl'), {'fixture-kind': kind})
        cell, = row(table, (1,))
        paragraph(cell, title, 'Heading1' if title != 'Cover' else None)
        return table

    def make(layout='plain', mutation=None):
        body = etree.Element(w_tag('body'))
        body.append(simple('SAP_COVER_PAGE', 'Cover'))
        if layout.startswith('mixed'):
            _, table, _, _, _ = mixed(layout == 'mixed_mm')
        else:
            table, _, _ = overview()
        body.append(table)
        if layout == 'wrapped':
            _, toc, _ = wrapper()
            body.append(toc)
        for n in (1, 2):
            body.append(simple('SAP_INSTRUCTIONAL_LAYOUT', f'Step {n}: Example'))
        body.append(simple('SAP_SECTION_LAYOUT', 'Example Challenge'))

        if mutation == 'duplicate':
            body.insert(3, deepcopy(body[2]))
        elif mutation == 'late_wrapper':
            body.insert(-2, wrapper()[1])
        elif mutation == 'mixed_plus_wrapper':
            body.insert(2, wrapper()[1])
        elif mutation == 'mixed_as_step':
            body.insert(-1, mixed(True)[1])
        elif mutation == 'unsupported':
            body[-2].set('fixture-kind', 'COMPLEX')
        elif mutation == 'wrong_step':
            next(body[-2].iter(w_tag('t'))).text = 'Step 3: Example'
        elif mutation == 'no_steps':
            body.remove(body[-3])
            body.remove(body[-2])
        elif mutation == 'nested':
            body[-2].find(f"{w_tag('tr')}/{w_tag('tc')}").append(
                etree.Element(w_tag('tbl'))
            )
        elif mutation == 'wrong_heading':
            next(body[-1].iter(w_tag('t'))).text = 'Unexpected section'
        elif mutation == 'wrong_cover':
            body[0].set('fixture-kind', 'COMPLEX')

        path = tmp_path / 'source.docx'
        write_package(path, body)
        return path, len(body.findall(w_tag('tbl')))

    return make


@pytest.mark.parametrize('layout', ['plain', 'wrapped', 'mixed_mm', 'mixed_co'])
def test_profile_layouts(make_case, layout):
    source, count = make_case(layout)
    original = source.read_bytes()
    plan = profiles.plan_profile(source)
    assert plan.tables == tuple(range(1, count + 1))
    assert plan.sections == ('Process Overview', 'Step 1: Example',
                             'Step 2: Example', 'Example Challenge')
    assert plan.mixed_overview == layout.startswith('mixed')
    assert plan.validation_options() == {
        'sap_cover': True, 'sap_toc': True,
        'sap_presentation': True,
        **({'sap_overview': True} if layout.startswith('mixed') else {}),
    }
    assert source.read_bytes() == original


@pytest.mark.parametrize('layout,mutation', [
    ('wrapped', 'duplicate'), ('plain', 'late_wrapper'),
    ('mixed_mm', 'mixed_plus_wrapper'), ('plain', 'mixed_as_step'),
    ('wrapped', 'unsupported'), ('wrapped', 'wrong_step'),
    ('wrapped', 'no_steps'), ('wrapped', 'nested'),
    ('mixed_co', 'wrong_heading'), ('mixed_mm', 'wrong_cover'),
])
def test_profile_rejects_unsafe_sequences(make_case, layout, mutation):
    source, _ = make_case(layout, mutation)
    before = source.read_bytes()
    with pytest.raises(ValueError):
        profiles.plan_profile(source)
    assert source.read_bytes() == before


@pytest.mark.parametrize('layout', ['wrapped', 'mixed_mm'])
@pytest.mark.parametrize('passes', [True, False])
def test_profile_publication_and_authorization(make_case, tmp_path, monkeypatch,
                                               layout, passes):
    source, count = make_case(layout)
    output = tmp_path / 'out.docx'
    reference = tmp_path / 'reference.docx'
    reference.write_bytes(source.read_bytes())
    before = (source.read_bytes(), reference.read_bytes())
    plan = profiles.plan_profile(source)
    calls = []

    def convert(src, ref, staged, tables, **options):
        assert (src, ref) == (source, reference)
        assert tables == list(range(1, count + 1))
        assert options == plan.conversion_options()
        assert not output.exists()
        staged.write_bytes(b'staged payload')
        calls.append('convert')
        return {'output': str(staged)}

    def validate(src, staged, **options):
        assert src == source
        assert staged.read_bytes() == b'staged payload'
        assert not output.exists()
        assert options == plan.validation_options()
        assert options.get('sap_overview', False) == (layout == 'mixed_mm')
        calls.append('validate')
        return {'integrity_passed': passes, 'counts': {'FAIL': int(not passes)},
                'checks': [{'name': 'Preservation',
                            'status': 'PASS' if passes else 'FAIL'}]}

    monkeypatch.setattr(converter, 'convert', convert)
    monkeypatch.setattr(validator, 'validate', validate)
    if passes:
        result = profiles.run_profile(source, reference, output)
        assert output.read_bytes() == b'staged payload'
        assert result['tables'] == list(plan.tables)
        assert result['sections'] == list(plan.sections)
        assert result['validation']['converted'] == str(output)
    else:
        with pytest.raises(profiles.ProfileValidationError, match='Preservation'):
            profiles.run_profile(source, reference, output)
        assert not output.exists()
    assert calls == ['convert', 'validate']
    assert before == (source.read_bytes(), reference.read_bytes())
    assert not list(tmp_path.glob('.ada-*'))
