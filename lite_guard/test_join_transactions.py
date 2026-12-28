"""Join transaction regressions against shipped functions with simulated Revit APIs."""
from types import SimpleNamespace
import unittest
from unittest.mock import Mock

from test_service_transactions import FakeTransaction, STATUS, load_definitions


class JoinTransactionTests(unittest.TestCase):
    def setUp(self):
        self.transaction = FakeTransaction()
        self.factory = Mock(return_value=self.transaction)
        self.geometry = Mock()
        self.joined, self.meet = set(), True
        self.geometry.AreElementsJoined.side_effect = (
            lambda d, a, b: (a.Id, b.Id) in self.joined)
        self.geometry.JoinGeometry.side_effect = (
            lambda d, a, b: self.joined.add((a.Id, b.Id)))
        self.preprocessor = Mock()
        self.doc = SimpleNamespace(ActiveView=SimpleNamespace(Id=10))
        self.elements = [SimpleNamespace(Id=1), SimpleNamespace(Id=2)]
        self.rules = [{'priority': 'Walls', 'join_with': 'Floors'}]
        self.cancel_message = 'Cancelled by user; completed changes were committed. Use Undo to revert this run.'
        self.service = load_definitions(
            'Services/join_service.py', only={'run_join', '_commit_join', '_count_lost', '_apply_join_order'},
            Transaction=self.factory, JoinFailuresPreprocessor=self.preprocessor,
            JOINABLE_CATEGORIES={'Walls': 1, 'Floors': 2},
            JOIN_CANCELLED_MESSAGE=self.cancel_message,
            _collect_elements=lambda d, bic, *a: (self.elements if bic == 1
                                                  else [SimpleNamespace(Id=3)]),
            _get_intersecting_elements=Mock(return_value=[SimpleNamespace(Id=3)]),
            _solids_meet=lambda a, b: self.meet,
            _same_design_option=Mock(return_value=True),
            eid_value=lambda value: value, JoinGeometryUtils=self.geometry, logger=Mock())

    def run_join(self, **kwargs):
        return self.service.run_join(self.rules, doc=self.doc, uidoc=Mock(), **kwargs)

    def test_committed_count_matches_processed_pairs(self):
        self.assertEqual(self.run_join(), (2, 0, 0, None))

    def test_pair_revit_unjoins_at_commit_is_an_error_not_a_join(self):
        commit = self.transaction.Commit

        def undo_one():
            self.joined.discard((1, 3))
            return commit()

        self.transaction.Commit = undo_one
        self.assertEqual(self.run_join(), (1, 0, 1, None))

    def test_an_error_revit_fixes_by_deleting_is_left_to_roll_back(self):
        service = load_definitions(
            'Services/join_service.py', only={'JoinFailuresPreprocessor'},
            IFailuresPreprocessor=object, clr_namespace=lambda n: n,
            FailureSeverity=SimpleNamespace(Warning='w', Error='e'),
            FailureResolutionType=SimpleNamespace(DeleteElements='delete'),
            FailureProcessingResult=SimpleNamespace(ProceedWithCommit='commit', Continue='go'))

        def run(*kinds):
            fails = [SimpleNamespace(GetSeverity=lambda: 'e', HasResolutions=lambda: True, kind=k,
                                     GetCurrentResolutionType=lambda k=k: k) for k in kinds]
            accessor = Mock()
            accessor.GetFailureMessages.return_value = fails
            result = service.JoinFailuresPreprocessor().PreprocessFailures(accessor)
            return result, [c.args[0].kind for c in accessor.ResolveFailure.call_args_list]
        self.assertEqual(run('delete'), ('go', []))
        self.assertEqual(run('unjoin', 'delete'), ('commit', ['unjoin']))

    def test_pair_that_only_shares_a_bounding_box_is_skipped(self):
        self.meet = False
        self.assertEqual(self.run_join(), (0, 2, 0, None))
        self.assertEqual(self.joined, set())

    def test_solids_meet_counts_the_pieces_of_the_union(self):
        def meet(union, fail=False):
            def boolean(a, b, op):
                if fail:
                    raise RuntimeError('boolean failed')
                return union
            service = load_definitions(
                'Services/join_service.py', only={'_solids_meet'},
                _element_solids=lambda el: [el], BooleanOperationsType=Mock(),
                BooleanOperationsUtils=SimpleNamespace(ExecuteBooleanOperation=boolean),
                SolidUtils=SimpleNamespace(SplitVolumes=lambda s: s))
            return service._solids_meet(['a'], ['b'])
        self.assertTrue(meet(['ab']))
        self.assertFalse(meet(['a', 'b']))
        self.assertTrue(meet(None, fail=True))              # unknown: leave it to Revit

    def test_selected_scope_reaches_pairs_from_the_cut_side(self):
        cut = SimpleNamespace(Id=3)
        scope = self.service.run_join.__globals__
        scope['_collect_elements'] = lambda d, bic, *a: [cut] if bic == 2 else []
        scope['_get_intersecting_elements'] = lambda d, el, bic, *a: (
            [SimpleNamespace(Id=1)] if (el.Id, bic) == (3, 1) else [])
        self.assertEqual(self.run_join(scope='Selected Elements', selected_ids=[3]),
                         (1, 0, 0, None))
        self.assertEqual(self.joined, {(1, 3)})             # the rule's priority side first

    def test_start_resets_options_then_preprocessor_is_configured(self):
        original_start = self.transaction.Start

        def reset_options():
            original_start()
            self.transaction.options = Mock()

        self.transaction.Start = reset_options
        self.run_join()
        self.transaction.options.SetFailuresPreprocessor.assert_called_once_with(
            self.preprocessor.return_value)
        self.transaction.options.SetForcedModalHandling.assert_called_once_with(True)

    def test_commit_rollback_returns_no_saved_joins(self):
        self.transaction.outcome = STATUS.RolledBack
        joined, _, errors, message = self.run_join()
        self.assertEqual(joined, 0)
        self.assertEqual(errors, 1)
        self.assertIn('RolledBack', message)
        self.assertEqual(self.transaction.rollbacks, 0)

    def test_commit_exception_rolls_back_and_clears_count(self):
        self.transaction.outcome = RuntimeError('Commit rejected')
        result = self.run_join()
        self.assertEqual(result[0], 0)
        self.assertIn('Commit rejected', result[3])
        self.assertEqual(self.transaction.rollbacks, 1)

    def test_pending_returns_unresolved_error_without_invalid_rollback(self):
        self.transaction.outcome = STATUS.Pending
        result = self.run_join()
        self.assertEqual(result[0], 0)
        self.assertIn('Pending', result[3])
        self.assertNotEqual(result[3], self.cancel_message)
        self.assertEqual(self.transaction.rollbacks, 0)

    def test_start_failure_is_returned_without_rollback(self):
        self.transaction.start_error = True
        result = self.run_join()
        self.assertEqual(result[0], 0)
        self.assertIn('Start failed', result[3])
        self.assertEqual(self.transaction.rollbacks, 0)

    def test_constructor_failure_preserves_result_contract(self):
        self.factory.side_effect = RuntimeError('No API context')
        self.assertEqual(self.run_join(), (0, 0, 1, 'No API context'))

    def test_option_configuration_failure_rolls_back_started_transaction(self):
        self.transaction.options.SetFailuresPreprocessor.side_effect = RuntimeError('Options failed')
        self.assertEqual(self.run_join()[0], 0)
        self.assertEqual(self.transaction.rollbacks, 1)

    def test_cancel_commits_partial_work_and_returns_distinct_notice(self):
        result = self.run_join(cancel_check=Mock(side_effect=[False, True]))
        self.assertEqual(result, (1, 0, 0, self.cancel_message))
        self.assertEqual(self.transaction.status, STATUS.Committed)

    def test_cancel_commit_failure_is_not_reported_as_successful_cancel(self):
        self.transaction.outcome = STATUS.RolledBack
        result = self.run_join(cancel_check=Mock(side_effect=[False, True]))
        self.assertEqual(result[0], 0)
        self.assertNotEqual(result[3], self.cancel_message)
        self.assertIn('RolledBack', result[3])

    def test_progress_exception_after_changes_rolls_back_and_clears_count(self):
        self.rules.append(dict(self.rules[0]))
        result = self.run_join(progress_callback=Mock(side_effect=[None, RuntimeError('UI failed')]))
        self.assertEqual(result[0], 0)
        self.assertIn('UI failed', result[3])
        self.assertEqual(self.transaction.rollbacks, 1)


if __name__ == '__main__':
    unittest.main()
