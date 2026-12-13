from windowsharness import cfg


def test_if_else_joins_after_both_arms():
    # SetFlag32: if (value) *ptr |= mask; else if (*ptr & mask) *ptr ^= mask;
    join, loop_exit = cfg.branch_info(0x4E4406)
    assert join == 0x4E4439 and not loop_exit


def test_loop_test_is_a_loop_exit():
    # the footer checksum's `for` loop test
    join, loop_exit = cfg.branch_info(0x4C08AB)
    assert join == 0x4C0920 and loop_exit


def test_switch_targets_come_from_the_jump_table():
    # OEMOpenChart's worker dispatches on the file type through a byte table and a jump table
    fn = cfg.function(0x4B407F)
    switch_block = fn.block_of[0x4B44B9]
    targets = fn.blocks[switch_block]
    assert len(set(targets)) >= 8
    assert all(fn.start <= t < fn.end for t in targets)


def test_data_in_the_code_is_not_decoded():
    fn = cfg.function(0x4B407F)
    assert 0x4B44C0 not in fn.block_of  # the jump table right after the jmp
