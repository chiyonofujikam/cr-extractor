"""
Validation Status Analyzer Module

Analyzes validation descriptions to determine validation status using multilingual
keyword-based rules, text normalization, and confidence scoring.
"""

import re
from typing import Tuple, List
from unicodedata import normalize


class ValidationAnalyzer:
    """
    Analyzes validation descriptions to determine validation status.

    Uses multilingual keyword matching, text normalization, and confidence scoring
    to classify validation descriptions as VALIDATED, NOT VALIDATED, TO BE REVIEWED,
    or UNKNOWN.
    """
    DEFAULT_CONFIDENCE_THRESHOLD = 0.7
    
    VALIDATED_KEYWORDS = {
        'validated', 'approved', 'accept', 'accepted', 'ok', 'okay', 'pass', 'passed',
        'complete', 'completed', 'done', 'finished', 'success', 'successful',
        'confirm', 'confirmed', 'verify', 'verified', 'validate', 'validation ok',
        'validation complete', 'validation passed', 'valid', 'comply', 'compliant',
        'conform', 'conformant', 'meet', 'meets', 'satisfy', 'satisfied', 'satisfactory',
        'correct', 'accurate', 'adequate', 'suitable', 'appropriate',
        'automatically', 'auto', 'tested', 'test',
        'validé', 'validée', 'validées', 'validés', 'approuvé', 'approuvée', 'approuvées',
        'approuvés', 'accepté', 'acceptée', 'acceptées', 'acceptés', 'acceptation',
        'ok', 'terminé', 'terminée', 'terminées', 'terminés', 'fini', 'finie', 'fini',
        'complet', 'complète', 'complètes', 'complets', 'complété', 'complétée',
        'réussi', 'réussie', 'réussies', 'réussis', 'succès', 'confirmer', 'confirmé',
        'confirmée', 'confirmées', 'confirmés', 'vérifier', 'vérifié', 'vérifiée',
        'vérifiées', 'vérifiés', 'validation ok', 'validation complète', 'validation réussie',
        'valide', 'conforme', 'conformes', 'conformité', 'satisfait', 'satisfaite',
        'satisfaites', 'satisfaisant', 'satisfaisante', 'correct', 'correcte', 'correctes',
        'adéquat', 'adéquate', 'adéquates', 'approprié', 'appropriée', 'appropriées',
        'automatiquement'
    }

    NOT_VALIDATED_KEYWORDS = {
        'reject', 'rejected', 'rejection', 'refuse', 'refused', 'refusal',
        'deny', 'denied', 'denial', 'not valid', 'invalid', 'not approved',
        'not accept', 'not accepted', 'fail', 'failed', 'failure', 'error',
        'errors', 'incorrect', 'wrong', 'incomplete', 'missing', 'missing',
        'deficient', 'deficiency', 'non-compliant', 'non compliant', 'non-compliant',
        'not comply', 'not compliant', 'not conform', 'not conformant',
        'not meet', 'not meets', 'not satisfy', 'not satisfied', 'unsatisfactory',
        'inadequate', 'unsuitable', 'inappropriate', 'to correct', 'to be corrected',
        'needs correction', 'requires correction', 'correction needed', 'corrections needed',
        'to review', 'needs review', 'requires review', 'review needed',
        'pending', 'waiting', 'on hold', 'blocked', 'blocking',
        'refusé', 'refusée', 'refusées', 'refusés', 'refus', 'rejeté', 'rejetée',
        'rejetées', 'rejetés', 'rejet', 'non valide', 'invalide', 'non approuvé',
        'non approuvée', 'non approuvées', 'non approuvés', 'non accepté',
        'non acceptée', 'non acceptées', 'non acceptés', 'échec', 'échoué', 'échouée',
        'erreur', 'erreurs', 'incorrect', 'incorrecte', 'incorrectes', 'faux', 'fausse',
        'fausses', 'incomplet', 'incomplète', 'incomplètes', 'manquant', 'manquante',
        'manquantes', 'déficient', 'déficiente', 'déficientes', 'déficience',
        'non conforme', 'non conformes', 'non conformité', 'ne satisfait pas',
        'ne satisfait pas', 'insatisfaisant', 'insatisfaisante', 'insatisfaisantes',
        'inadéquat', 'inadéquate', 'inadéquates', 'inapproprié', 'inappropriée',
        'inappropriées', 'à corriger', 'à être corrigé', 'correction nécessaire',
        'corrections nécessaires', 'nécessite correction', 'nécessite des corrections',
        'à revoir', 'nécessite révision', 'nécessite une révision', 'révision nécessaire',
        'en attente', 'en cours', 'bloqué', 'bloquée', 'bloquées', 'bloqués'
    }

    VALIDATED_PATTERNS = [
        r'^\s*(?:ok|okay|ok\.)\s*$',
        r'\b(?:automatically|auto)\s+validated\b',
        r'\bvalidated\s+by\b',
        r'\b(?:tested|test)\s+and\s+validated\b',
        r'\bvalidated\s+(?:ok|okay|ok\.)\b',
        r'\b(?:tested|test)\s+and\s+validated\s+(?:ok|okay|ok\.)\b',
        r'\b(?:tested|test)\s+(?:ok|okay|ok\.)\b',
        r'\b(?:cr|change\s+request)\s+(?:tested|test)\s+(?:ok|okay|ok\.)\b',
        r'\bvalidation\s+(?:ok|complete|passed|successful|valid)\b',
        r'\b(?:is|are|was|were)\s+validated\b',
        r'\b(?:is|are|was|were)\s+approved\b',
        r'\b(?:has|have)\s+been\s+(?:validated|approved|accepted)\b',
        r'\b(?:validated|approved|accepted)\s+(?:by|via|through)\b',
        r'\bvalidation\s+(?:réussie|complète|ok|valide)\b',
        r'\b(?:est|sont|était|étaient)\s+validé(?:e|es|s)?\b',
        r'\b(?:est|sont|était|étaient)\s+approuvé(?:e|es|s)?\b',
        r'\b(?:a|ont)\s+été\s+(?:validé|approuvé|accepté)(?:e|es|s)?\b',
    ]

    NOT_VALIDATED_PATTERNS = [
        r'\b(?:not|no)\s+(?:valid|validated|approved|accepted)\b',
        r'\b(?:is|are|was|were)\s+(?:not|not)\s+(?:valid|validated|approved)\b',
        r'\b(?:needs?|requires?)\s+(?:correction|review|revision)\b',
        r'\b(?:to|must)\s+be\s+(?:corrected|reviewed|revised)\b',
        r'\b(?:non|pas)\s+(?:validé|approuvé|accepté)(?:e|es|s)?\b',
        r'\b(?:nécessite|besoin)\s+(?:correction|révision|revoir)\b',
        r'\b(?:à|doit)\s+être\s+(?:corrigé|revisé|revu)(?:e|es|s)?\b',
        r'\b(?:est|sont)\s+(?:à|en)\s+(?:corriger|revoir|révision)\b',
    ]

    def __init__(self, confidence_threshold: float = None):
        """
        Initialize the ValidationAnalyzer.

        Args:
            confidence_threshold: Minimum confidence score (0.0-1.0) required to
                classify as VALIDATED or NOT VALIDATED. Below this threshold,
                status will be "TO BE REVIEWED". If None, uses DEFAULT_CONFIDENCE_THRESHOLD.
        """
        self.confidence_threshold = confidence_threshold if confidence_threshold is not None else self.DEFAULT_CONFIDENCE_THRESHOLD
        self.validated_patterns = [re.compile(pattern, re.IGNORECASE) for pattern in self.VALIDATED_PATTERNS]
        self.not_validated_patterns = [re.compile(pattern, re.IGNORECASE) for pattern in self.NOT_VALIDATED_PATTERNS]

    def normalize_text(self, text: str) -> str:
        """
        Normalize text by removing accents, converting to lowercase, and removing extra whitespace.

        Args:
            text: Input text to normalize.

        Returns:
            Normalized text string.
        """
        if not text or not isinstance(text, str):
            return ""

        text = ''.join(
            char
            for char in normalize('NFD', text)
            if not (0x300 <= ord(char) <= 0x36F)
        )
        return re.sub(r'\s+', ' ', text.lower().strip())

    def calculate_keyword_score(self, normalized_text: str, keywords: set) -> float:
        """
        Calculate a score based on keyword matches.

        Args:
            normalized_text: Normalized text to search in.
            keywords: Set of keywords to search for.

        Returns:
            Score between 0.0 and 1.0 based on keyword matches.
        """
        if not normalized_text:
            return 0.0

        words = set(normalized_text.split())
        matches = words.intersection(keywords)
        if not matches:
            return 0.0

        match_count = len(matches)
        word_count = len(words)
        base_score = min(match_count / max(word_count, 1), 1.0)
        if match_count > 1:
            base_score = min(base_score * 1.2, 1.0)

        return base_score
    
    def check_patterns(self, text: str, patterns: List[re.Pattern]) -> int:
        """
        Check how many patterns match in the text.

        Args:
            text: Text to search in.
            patterns: List of compiled regex patterns.

        Returns:
            Number of matching patterns.
        """
        if not text:
            return 0

        matches = sum(1 for pattern in patterns if pattern.search(text))
        return matches
    
    def analyze(self, validation_description: str) -> Tuple[str, float, str, str]:
        """
        Analyze validation description and return status with confidence score.

        Args:
            validation_description: The validation description text to analyze.

        Returns:
            Tuple of (status, confidence_score, crs_atvcm, crs_anovte) where:
            - status: One of "VALIDATED", "NOT VALIDATED", "TO BE REVIEWED", "UNKNOWN"
            - confidence_score: Float between 0.0 and 1.0 indicating confidence
            - crs_atvcm: String of matched atvcm identifiers joined by '\n', empty if none found
            - crs_anovte: String of matched ANOVTE identifiers joined by '\n', empty if none found

        Note:
            "UNKNOWN" is only returned when validation_description is empty or None.
            For non-empty descriptions, always returns "VALIDATED", "NOT VALIDATED", or "TO BE REVIEWED".
        """
        if not validation_description or not isinstance(validation_description, str):
            return ("UNKNOWN", 0.0, "", "")

        validation_description = validation_description.strip()
        if not validation_description:
            return ("UNKNOWN", 0.0, "", "")

        atvcm_pattern = re.compile(r'\batvcm\d+\b', re.IGNORECASE)
        anovte_pattern = re.compile(r'\bANOVTE-\d+\b', re.IGNORECASE)
        atvcm_matches = atvcm_pattern.findall(validation_description)
        anovte_matches = anovte_pattern.findall(validation_description)
        crs_atvcm = '\n'.join(set(atvcm_matches)) if atvcm_matches else ""
        crs_anovte = '\n'.join(set(anovte_matches)) if anovte_matches else ""
        if atvcm_matches or anovte_matches:
            return ("TO BE REVIEWED", 0.9, crs_atvcm, crs_anovte)

        normalized = self.normalize_text(validation_description)
        description_for_patterns = re.sub(r'\s+', ' ', validation_description.strip())

        standalone_positive_pattern = re.compile(r'^\s*(?:ok|okay|ok\.)\s*$', re.IGNORECASE)
        if standalone_positive_pattern.match(validation_description.strip()):
            return ("VALIDATED", 0.95, crs_atvcm, crs_anovte)

        validated_keyword_score = self.calculate_keyword_score(normalized, self.VALIDATED_KEYWORDS)
        not_validated_keyword_score = self.calculate_keyword_score(normalized, self.NOT_VALIDATED_KEYWORDS)
        
        validated_pattern_matches = self.check_patterns(description_for_patterns, self.validated_patterns)
        not_validated_pattern_matches = self.check_patterns(description_for_patterns, self.not_validated_patterns)

        validated_pattern_score = min(validated_pattern_matches * 0.3, 1.0)
        if validated_pattern_matches > 0 and standalone_positive_pattern.match(validation_description.strip()):
            validated_pattern_score = 1.0
        if validated_pattern_matches > 0:
            auto_validated_pattern = re.compile(r'\b(?:automatically|auto)\s+validated\b', re.IGNORECASE)
            validated_by_pattern = re.compile(r'\bvalidated\s+by\b', re.IGNORECASE)
            tested_validated_pattern = re.compile(r'\b(?:tested|test)\s+and\s+validated\b', re.IGNORECASE)
            validated_ok_pattern = re.compile(r'\bvalidated\s+(?:ok|okay|ok\.)\b', re.IGNORECASE)
            tested_ok_pattern = re.compile(r'\b(?:tested|test)\s+(?:ok|okay|ok\.)\b', re.IGNORECASE)
            cr_tested_ok_pattern = re.compile(r'\b(?:cr|change\s+request)\s+(?:tested|test)\s+(?:ok|okay|ok\.)\b', re.IGNORECASE)
            
            if (auto_validated_pattern.search(description_for_patterns) or 
                validated_by_pattern.search(description_for_patterns) or
                tested_validated_pattern.search(description_for_patterns) or
                validated_ok_pattern.search(description_for_patterns) or
                tested_ok_pattern.search(description_for_patterns) or
                cr_tested_ok_pattern.search(description_for_patterns)):
                validated_pattern_score = 1.0

        not_validated_pattern_score = min(not_validated_pattern_matches * 0.2, 1.0)
        
        has_validated = 'validated' in normalized or 'validé' in normalized
        has_ok = 'ok' in normalized or 'okay' in normalized
        has_tested = 'tested' in normalized or 'test' in normalized
        
        if has_validated:
            if validated_keyword_score > 0:
                validated_keyword_score = min(validated_keyword_score * 1.5, 1.0)
            else:
                validated_keyword_score = 0.8
        
        if has_validated and has_ok:
            validated_keyword_score = min(validated_keyword_score * 1.3, 1.0)
        
        if has_tested and has_validated:
            validated_keyword_score = min(validated_keyword_score * 1.2, 1.0)
        
        if len(normalized.split()) <= 2 and validated_keyword_score > 0:
            validated_keyword_score = min(validated_keyword_score * 1.3, 1.0)

        validated_score = max(validated_keyword_score, validated_pattern_score)
        not_validated_score = max(not_validated_keyword_score, not_validated_pattern_score)
        
        has_validated_word = has_validated or 'validée' in normalized
        if has_validated_word and not_validated_score < 0.5:
            if validated_score >= 0.4 or validated_pattern_score > 0:
                return ("VALIDATED", max(validated_score, 0.85), crs_atvcm, crs_anovte)
        
        if has_validated and has_ok and not_validated_score < 0.3:
            return ("VALIDATED", 0.95, crs_atvcm, crs_anovte)
        
        if has_tested and has_validated and not_validated_score < 0.3:
            return ("VALIDATED", 0.9, crs_atvcm, crs_anovte)
        
        if validated_score == not_validated_score and validated_score >= self.confidence_threshold:
            return ("VALIDATED", validated_score, crs_atvcm, crs_anovte)

        if validated_score > not_validated_score and validated_score >= self.confidence_threshold:
            return ("VALIDATED", validated_score, crs_atvcm, crs_anovte)

        if not_validated_score > validated_score and not_validated_score >= self.confidence_threshold:
            return ("NOT VALIDATED", not_validated_score, crs_atvcm, crs_anovte)

        if validated_score > 0 and len(normalized.split()) <= 3:
            if validated_score >= 0.5:
                return ("VALIDATED", validated_score, crs_atvcm, crs_anovte)

        if has_validated_word and validated_score >= 0.4:
            return ("VALIDATED", validated_score, crs_atvcm, crs_anovte)

        if validated_score > 0 or not_validated_score > 0:
            return ("TO BE REVIEWED", max(validated_score, not_validated_score), crs_atvcm, crs_anovte)

        return ("TO BE REVIEWED", 0.3, crs_atvcm, crs_anovte)

def analyze_validation_status(validation_description: str, confidence_threshold: float = None) -> str:
    """
    Convenience function to analyze a single validation description.

    Args:
        validation_description: The validation description text to analyze.
        confidence_threshold: Minimum confidence score for classification.
            If None, uses ValidationAnalyzer.DEFAULT_CONFIDENCE_THRESHOLD.

    Returns:
        Validation status string: "VALIDATED", "NOT VALIDATED", "TO BE REVIEWED", or "UNKNOWN"
    """
    analyzer = ValidationAnalyzer(confidence_threshold=confidence_threshold)
    status, _, _, _ = analyzer.analyze(validation_description)
    return status
