# -*- coding: utf-8 -*-
"""
Families Scanners (Phase 5)
Loadable families and family types nothing uses. "Used" is Snippets.usage: placed
elements of every class (tags are not FamilyInstances) and the types other types name.

Copyright (c) 2025 T3Lab
"""

__author__ = "T3Lab"

from Autodesk.Revit.DB import BuiltInCategory, Family, FamilySymbol

from Snippets import usage

from .purge_scanner import BasePurgeScanner
from .revit_utils import _eid_int

# Families the Annotation Families category lists; Unused Families leaves them out.
ANNOTATION_CATEGORIES = (
    'OST_GenericAnnotation', 'OST_Tags', 'OST_Callouts', 'OST_DoorTags',
    'OST_WindowTags', 'OST_RoomTags', 'OST_WallTags', 'OST_AreaTags',
    'OST_MEPSpaceTags')


def _category_ids(names):
    return set(int(getattr(BuiltInCategory, name)) for name in names)


class _FamilyScanner(BasePurgeScanner):
    """Families of some categories without a type in use."""

    CATEGORIES = None               # BuiltInCategory names; None = every category
    EXCLUDED = ()
    TYPE_LABEL = 'Family'
    WHAT = 'families'

    def scan(self):
        wanted = _category_ids(self.CATEGORIES) if self.CATEGORIES else None
        excluded = _category_ids(self.EXCLUDED)
        families = []
        for family in self.elements_of(Family):
            if not family.FamilyCategory:
                continue
            category = _eid_int(family.FamilyCategory.Id)
            if category in excluded or (wanted is not None and category not in wanted):
                continue
            if len(list(family.GetFamilySymbolIds())):
                families.append(family)
        if not families:
            return []
        self.report_progress(0, 0, "Collecting placed families...")
        return self.collect_unused(
            families, usage.families_in_use(self.doc),
            lambda f: {'type': self.TYPE_LABEL, 'category': f.FamilyCategory.Name,
                       'type_count': len(list(f.GetFamilySymbolIds())), 'instance_count': 0},
            self.WHAT)


class DetailComponentsScanner(_FamilyScanner):
    CATEGORIES = ('OST_DetailComponents',)
    TYPE_LABEL = 'Detail Component'
    WHAT = 'detail components'


class UnusedFamiliesScanner(_FamilyScanner):
    EXCLUDED = ANNOTATION_CATEGORIES


class AnnotationFamiliesScanner(_FamilyScanner):
    CATEGORIES = ANNOTATION_CATEGORIES
    TYPE_LABEL = 'Annotation'
    WHAT = 'annotation families'


class ProfileFamiliesScanner(_FamilyScanner):
    CATEGORIES = ('OST_ProfileFamilies',)
    TYPE_LABEL = 'Profile'
    WHAT = 'profile families'


class UnusedFamilyTypesScanner(BasePurgeScanner):
    """Family types (symbols) nothing uses."""

    def scan(self):
        self.report_progress(0, 0, "Collecting placed types...")
        symbols = [s for s in self.elements_of(FamilySymbol)
                   if s.Family and s.Family.FamilyCategory]
        return self.collect_unused(
            symbols, usage.types_in_use(self.doc),
            lambda s: {'type': 'Family Type', 'family': s.Family.Name,
                       'category': s.Family.FamilyCategory.Name, 'instance_count': 0},
            "family types")
