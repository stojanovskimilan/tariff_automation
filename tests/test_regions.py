import unittest
from ntr_to_standard import RegionManager

class TestRegionManager(unittest.TestCase):
    
    def setUp(self):
        self.rm = RegionManager()
    
    def test_add_region(self):
        """Test region addition."""
        id1 = self.rm.add_region('CH', country='CH')
        self.assertEqual(id1, 1)
        
        id2 = self.rm.add_region('Zone_1', identifier_string='Zone 1')
        self.assertEqual(id2, 2)
    
    def test_deduplication(self):
        """Test region deduplication.""" 
        id1 = self.rm.add_region('CH', country='CH')
        id2 = self.rm.add_region('CH', country='CH')  # Same region
        self.assertEqual(id1, id2)

if __name__ == '__main__':
    unittest.main()
