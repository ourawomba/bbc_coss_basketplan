<?php
if (!defined('ABSPATH')) {
    exit;
}

function bbc_basketplan_meta_fields() {
    return array(
        'match_id',
        'team',
        'game_no',
        'league',
        'round',
        'date',
        'time',
        'home',
        'away',
        'is_home',
        'hall',
        'result',
        'status',
    );
}

add_action('init', 'bbc_basketplan_register_cpt');
function bbc_basketplan_register_cpt() {
    register_post_type('match', array(
        'labels'              => array(
            'name'          => __('Matchs', 'bbc-coss-basketplan'),
            'singular_name' => __('Match', 'bbc-coss-basketplan'),
            'add_new_item'  => __('Ajouter un match', 'bbc-coss-basketplan'),
            'edit_item'     => __('Consulter le match', 'bbc-coss-basketplan'),
        ),
        'public'              => true,
        'publicly_queryable'  => false,
        'exclude_from_search' => true,
        'show_ui'             => true,
        'show_in_menu'        => true,
        'show_in_rest'        => true,
        'show_in_admin_bar'   => false,
        'supports'            => array('title'),
        'capability_type'     => 'post',
        'map_meta_cap'        => true,
        'rewrite'             => false,
        'query_var'           => false,
        'has_archive'         => false,
    ));

    foreach (bbc_basketplan_meta_fields() as $field) {
        register_post_meta('match', 'bbc_' . $field, array(
            'type'              => 'string',
            'single'            => true,
            'show_in_rest'      => true,
            'sanitize_callback' => 'sanitize_text_field',
            'auth_callback'     => function () {
                return current_user_can('edit_posts');
            },
        ));
    }
}

add_action('init', 'bbc_basketplan_register_taxonomy');
function bbc_basketplan_register_taxonomy() {
    register_taxonomy('bbc_equipe', array('match'), array(
        'labels'            => array(
            'name'          => __('Équipes', 'bbc-coss-basketplan'),
            'singular_name' => __('Équipe', 'bbc-coss-basketplan'),
        ),
        'hierarchical'      => false,
        'public'            => true,
        'show_ui'           => true,
        'show_admin_column' => true,
        'show_in_rest'      => true,
        'rewrite'           => array('slug' => 'equipes'),
    ));
}

add_action('restrict_manage_posts', 'bbc_basketplan_admin_team_filter');
function bbc_basketplan_admin_team_filter($post_type) {
    if ($post_type !== 'match') {
        return;
    }
    $selected = isset($_GET['bbc_equipe']) ? sanitize_text_field(wp_unslash($_GET['bbc_equipe'])) : '';
    $terms = get_terms(array(
        'taxonomy'   => 'bbc_equipe',
        'hide_empty' => false,
    ));
    if (is_wp_error($terms) || empty($terms)) {
        return;
    }
    echo '<select name="bbc_equipe" id="bbc-equipe-filter">';
    echo '<option value="">' . esc_html__('Toutes les équipes', 'bbc-coss-basketplan') . '</option>';
    foreach ($terms as $term) {
        printf(
            '<option value="%s"%s>%s</option>',
            esc_attr($term->slug),
            selected($selected, $term->slug, false),
            esc_html($term->name)
        );
    }
    echo '</select>';
}

add_filter('parse_query', 'bbc_basketplan_admin_team_filter_query');
function bbc_basketplan_admin_team_filter_query($query) {
    global $pagenow;
    if (!is_admin() || $pagenow !== 'edit.php') {
        return $query;
    }
    if ($query->get('post_type') !== 'match' || empty($_GET['bbc_equipe'])) {
        return $query;
    }
    $slug = sanitize_text_field(wp_unslash($_GET['bbc_equipe']));
    $query->set('tax_query', array(array(
        'taxonomy' => 'bbc_equipe',
        'field'    => 'slug',
        'terms'    => $slug,
    )));
    return $query;
}
