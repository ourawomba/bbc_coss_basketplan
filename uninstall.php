<?php
if (!defined('WP_UNINSTALL_PLUGIN')) {
    exit;
}

$bbc_posts = get_posts(array(
    'post_type'      => 'match',
    'post_status'    => 'any',
    'posts_per_page' => -1,
    'fields'         => 'ids',
    'no_found_rows'  => true,
));
foreach ($bbc_posts as $bbc_post_id) {
    wp_delete_post($bbc_post_id, true);
}

$bbc_terms = get_terms(array(
    'taxonomy'   => 'bbc_equipe',
    'hide_empty' => false,
));
if (!is_wp_error($bbc_terms)) {
    foreach ($bbc_terms as $bbc_term) {
        wp_delete_term($bbc_term->term_id, 'bbc_equipe');
    }
}
