"""Exercise discovery safeguards with disposable fixtures, never real datasets."""
import hashlib
import importlib.util
import tempfile
import unittest
from pathlib import Path

PROJECT = Path(__file__).resolve().parents[1]
SCRIPT = PROJECT / 'skills/validate-python-export/scripts/resolve_job.py'
spec = importlib.util.spec_from_file_location('resolve_python_job', SCRIPT)
resolver = importlib.util.module_from_spec(spec)
spec.loader.exec_module(resolver)


class ResolverTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(prefix='joaoai-validator-')
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.index = self.root / 'from_python/example'
        for name in ['input/source', 'input/base', 'input/user', 'output/v1']:
            (self.index/name).mkdir(parents=True)
        self.put('input/source/raw.xlsx')
        self.put('input/base/template.xlsx')
        self.put('output/v1/results.xlsx')

    def put(self, name, data=b'fixture'):
        path=self.index/name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(data)
        return path

    def snapshot(self):
        return {str(p.relative_to(self.root)):hashlib.sha256(p.read_bytes()).hexdigest()
                for p in self.root.rglob('*') if p.is_file()}

    def test_numeric_version_beats_lexical_and_no_mutation(self):
        self.put('output/v9/old.xlsx')
        self.put('output/v10/latest.xlsx')
        before=self.snapshot()
        job=resolver.resolve_job(self.root, 'example')
        self.assertEqual(job['version_number'],10)
        self.assertEqual(Path(job['review_pairs'][0]['reviewed']).name,'latest_newversion.xlsx')
        self.assertEqual(before,self.snapshot())

    def test_originals_only_and_all_exports_accounted_for(self):
        self.put('output/v1/results_newversion.xlsx')
        self.put('output/v1/results_newversion_2.xlsx')
        self.put('output/v1/~$results.xlsx')
        self.put('output/v1/second.XLSX')
        self.put('output/v1/validation/run/temporary.xlsx')
        job=resolver.resolve_job(self.root,'EXAMPLE')
        self.assertEqual({Path(p).name for p in job['all_original_exports']},{'results.xlsx','second.XLSX'})
        self.assertTrue(next(p for p in job['review_pairs'] if Path(p['original']).name=='results.xlsx')['reviewed_exists'])

    def test_read_guides_and_multiple_sources_bases(self):
        self.put('input/user/guide.txt')
        self.put('guide.md')
        self.put('input/source/nested/processing-rules.md')
        self.put('input/source/more.csv')
        self.put('input/base/other.xlsx')
        job=resolver.resolve_job(self.root,'example')
        self.assertEqual(len(job['guide_files']),3)
        self.assertEqual(len(job['source_data_files']),2)
        self.assertEqual(len(job['base_workbooks']),2)

    def test_empty_latest_blocks_instead_of_falling_back(self):
        (self.index/'output/v2').mkdir()
        with self.assertRaisesRegex(resolver.JobError,'Newest version v2'):
            resolver.resolve_job(self.root,'example')

    def test_latest_with_only_reviews_blocks(self):
        self.put('output/v2/results_newversion.xlsx')
        with self.assertRaisesRegex(resolver.JobError,'no original'):
            resolver.resolve_job(self.root,'example')

    def test_equal_numeric_versions_are_ambiguous(self):
        self.put('output/v01/other.xlsx')
        with self.assertRaisesRegex(resolver.JobError,'Ambiguous numeric version'):
            resolver.resolve_job(self.root,'example')

    def test_explicit_export_is_selected_only_from_latest(self):
        self.put('output/v2/two.xlsx')
        self.put('output/v2/three.xlsx')
        job=resolver.resolve_job(self.root,'example',['two.xlsx','TWO.XLSX'])
        self.assertEqual(len(job['selected_exports']),1)
        with self.assertRaisesRegex(resolver.JobError,'newest version'):
            resolver.resolve_job(self.root,'example',['results.xlsx'])

    def test_index_and_export_traversal_rejected(self):
        for code in ['../example','a/b','a\\b','..','_template_']:
            with self.subTest(code=code), self.assertRaises(resolver.JobError):
                resolver.resolve_job(self.root,code)
        for name in ['../results.xlsx','x\\results.xlsx','/results.xlsx']:
            with self.subTest(name=name), self.assertRaises(resolver.JobError):
                resolver.resolve_job(self.root,'example',[name])

    def test_review_name_does_not_chain(self):
        for name in ['results_newversion.xlsx','results_newversion_2.xlsx','~$results.xlsx','results.xlsm']:
            with self.subTest(name=name),self.assertRaises(resolver.JobError):
                resolver.reviewed_path(Path(name))

    def test_missing_index_and_input_have_clear_blockers(self):
        with self.assertRaisesRegex(resolver.JobError,'index directory'):
            resolver.resolve_job(self.root,'other')
        (self.index/'input/base/template.xlsx').unlink()
        with self.assertRaisesRegex(resolver.JobError,'No base workbooks'):
            resolver.resolve_job(self.root,'example')

    def test_outside_scope_is_rejected(self):
        with self.assertRaisesRegex(resolver.JobError,'leaves the selected scope'):
            resolver.confined(self.root/'outside.xlsx',self.index)


if __name__=='__main__':
    unittest.main()
