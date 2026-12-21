<?php
if (!defined('ABSPATH')) {
    exit;
}

function bbc_basketplan_query_matches($args) {
    $defaults = array(
        'team'        => '',
        'status'      => null,
        'status_in'   => null,
        'date_min'    => '',
        'date_max'    => '',
        'order'       => 'ASC',
        'posts_per_page' => 10,
    );
    $args = wp_parse_args($args, $defaults);

    $query_args = array(
        'post_type'      => 'match',
        'post_status'    => 'publish',
        'posts_per_page' => $args['posts_per_page'],
        'no_found_rows'  => true,
        'meta_query'     => array(
            'relation'        => 'AND',
            'bbc_date_clause'  => array('key' => 'bbc_date', 'compare' => 'EXISTS'),
            'bbc_time_clause'  => array('key' => 'bbc_time', 'compare' => 'EXISTS'),
        ),
        'orderby'        => array(
            'bbc_date_clause' => $args['order'],
            'bbc_time_clause' => $args['order'],
        ),
    );

    if ($args['team'] !== '') {
        $query_args['tax_query'] = array(array(
            'taxonomy' => 'bbc_equipe',
            'field'    => 'name',
            'terms'    => $args['team'],
        ));
    }
    if ($args['status'] !== null) {
        $query_args['meta_query'][] = array('key' => 'bbc_status', 'value' => $args['status']);
    }
    if (is_array($args['status_in'])) {
        $query_args['meta_query'][] = array('key' => 'bbc_status', 'value' => $args['status_in'], 'compare' => 'IN');
    }
    if ($args['date_min'] !== '') {
        $query_args['meta_query'][] = array('key' => 'bbc_date', 'value' => $args['date_min'], 'compare' => '>=', 'type' => 'CHAR');
    }
    if ($args['date_max'] !== '') {
        $query_args['meta_query'][] = array('key' => 'bbc_date', 'value' => $args['date_max'], 'compare' => '<=', 'type' => 'CHAR');
    }

    return new WP_Query($query_args);
}

function bbc_basketplan_get_match($post_id) {
    $match = array();
    foreach (bbc_basketplan_meta_fields() as $field) {
        $match[$field] = get_post_meta($post_id, 'bbc_' . $field, true);
    }
    return $match;
}

function bbc_basketplan_format_date($date, $time) {
    $timestamp = strtotime($date . ($time !== '' ? ' ' . $time : ''));
    $formatted = $timestamp ? date_i18n('d.m.Y', $timestamp) : $date;
    if ($time !== '') {
        $formatted .= ' ' . esc_html($time);
    }
    return $formatted;
}

function bbc_basketplan_opponent_and_venue($match) {
    if ($match['is_home'] === '1') {
        return array('opponent' => $match['away'], 'venue' => __('à domicile', 'bbc-coss-basketplan'));
    }
    if ($match['is_home'] === '0') {
        return array('opponent' => $match['home'], 'venue' => __('à l\'extérieur', 'bbc-coss-basketplan'));
    }
    return array('opponent' => $match['home'] . ' - ' . $match['away'], 'venue' => '');
}

function bbc_basketplan_render_row($match, $labels) {
    $opponent = bbc_basketplan_opponent_and_venue($match);
    $cells = array();
    $cells[] = esc_html(bbc_basketplan_format_date($match['date'], $match['time']));
    $cells[] = esc_html($opponent['opponent']);
    $cells[] = $opponent['venue'] !== '' ? esc_html($opponent['venue']) : '';
    if ($match['status'] === 'programme') {
        $cells[] = $match['hall'] !== '' ? esc_html($match['hall']) : '';
    } else {
        $cells[] = $match['result'] !== '' ? esc_html($match['result']) : esc_html__('—', 'bbc-coss-basketplan');
    }
    $html = '<tr class="bbc-matchs-row bbc-matchs-' . esc_attr($match['status']) . '">';
    foreach ($cells as $i => $cell) {
        $label = isset($labels[$i]) ? $labels[$i] : '';
        $html .= '<td' . ($label !== '' ? ' data-label="' . esc_attr($label) . '"' : '') . '>' . $cell . '</td>';
    }
    return $html . '</tr>';
}

function bbc_basketplan_render_table($matches, $show_score_header) {
    $labels = array(
        __('Date', 'bbc-coss-basketplan'),
        __('Adversaire', 'bbc-coss-basketplan'),
        __('Lieu', 'bbc-coss-basketplan'),
        $show_score_header ? __('Score', 'bbc-coss-basketplan') : __('Salle', 'bbc-coss-basketplan'),
    );
    $html = '<table class="bbc-matchs-table">';
    $html .= '<thead><tr>';
    foreach ($labels as $label) {
        $html .= '<th>' . esc_html($label) . '</th>';
    }
    $html .= '</tr></thead><tbody>';
    foreach ($matches as $match) {
        $html .= bbc_basketplan_render_row($match, $labels);
    }
    return $html . '</tbody></table>';
}

add_shortcode('matchs_equipe', 'bbc_basketplan_shortcode_matchs_equipe');
function bbc_basketplan_shortcode_matchs_equipe($atts) {
    if (is_admin() || (defined('REST_REQUEST') && REST_REQUEST)) {
        return '';
    }
    $atts = shortcode_atts(array(
        'team'   => '',
        'limit'  => 10,
        'statut' => 'programme',
        'passes' => 10,
    ), $atts, 'matchs_equipe');

    $team = sanitize_text_field($atts['team']);
    if ($team === '') {
        $queried = get_queried_object();
        if ($queried instanceof WP_Term && $queried->taxonomy === 'bbc_equipe') {
            $team = $queried->name;
        } elseif ($queried instanceof WP_Post) {
            $terms = get_the_terms($queried->ID, 'bbc_equipe');
            if (is_array($terms) && !empty($terms)) {
                $team = $terms[0]->name;
            }
        }
    }
    if ($team === '') {
        return '';
    }

    $limit = max(1, (int) $atts['limit']);
    $passes = max(0, (int) $atts['passes']);
    $statut = sanitize_text_field($atts['statut']);

    $html = '<div class="bbc-matchs-equipe" data-team="' . esc_attr($team) . '">';

    $upcoming = bbc_basketplan_query_matches(array(
        'team'           => $team,
        'status'         => $statut !== '' ? $statut : 'programme',
        'order'          => 'ASC',
        'posts_per_page' => $limit,
    ));
    if ($upcoming->have_posts()) {
        $html .= '<h3 class="bbc-matchs-title">' . esc_html__('Prochains matchs', 'bbc-coss-basketplan') . '</h3>';
        $matches = array();
        foreach ($upcoming->posts as $post) {
            $matches[] = bbc_basketplan_get_match($post->ID);
        }
        $html .= bbc_basketplan_render_table($matches, false);
    }

    if ($passes > 0) {
        $past = bbc_basketplan_query_matches(array(
            'team'           => $team,
            'status_in'      => array('joue', 'forfait'),
            'order'          => 'DESC',
            'posts_per_page' => $passes,
        ));
        if ($past->have_posts()) {
            $html .= '<h3 class="bbc-matchs-title">' . esc_html__('Matchs passés', 'bbc-coss-basketplan') . '</h3>';
            $matches = array();
            foreach ($past->posts as $post) {
                $matches[] = bbc_basketplan_get_match($post->ID);
            }
            $html .= bbc_basketplan_render_table($matches, true);
        }
    }

    return $html . '</div>';
}

add_shortcode('semaine_club', 'bbc_basketplan_shortcode_semaine_club');
function bbc_basketplan_shortcode_semaine_club($atts) {
    if (is_admin() || (defined('REST_REQUEST') && REST_REQUEST)) {
        return '';
    }
    $atts = shortcode_atts(array(), $atts, 'semaine_club');

    $monday = date('Y-m-d', strtotime('monday this week'));
    $sunday = date('Y-m-d', strtotime('sunday this week'));

    $query = bbc_basketplan_query_matches(array(
        'date_min'       => $monday,
        'date_max'       => $sunday,
        'order'          => 'ASC',
        'posts_per_page' => -1,
    ));
    if (!$query->have_posts()) {
        return '<div class="bbc-semaine-club"><p>' . esc_html__('Aucun match cette semaine.', 'bbc-coss-basketplan') . '</p></div>';
    }

    $by_team = array();
    foreach ($query->posts as $post) {
        $match = bbc_basketplan_get_match($post->ID);
        $team = $match['team'] !== '' ? $match['team'] : __('Équipe inconnue', 'bbc-coss-basketplan');
        $by_team[$team][] = $match;
    }
    ksort($by_team);

    $html = '<div class="bbc-semaine-club">';
    $html .= '<p class="bbc-semaine-periode">' . esc_html(sprintf(__('Semaine du %s au %s', 'bbc-coss-basketplan'), date_i18n('d.m.Y', strtotime($monday)), date_i18n('d.m.Y', strtotime($sunday)))) . '</p>';
    foreach ($by_team as $team => $matches) {
        $html .= '<h3 class="bbc-semaine-equipe">' . esc_html($team) . '</h3>';
        $html .= '<ul class="bbc-semaine-liste">';
        foreach ($matches as $match) {
            $opponent = bbc_basketplan_opponent_and_venue($match);
            $line = bbc_basketplan_format_date($match['date'], $match['time'])
                . ' — ' . $opponent['opponent']
                . ($opponent['venue'] !== '' ? ' (' . $opponent['venue'] . ')' : '');
            if ($match['status'] === 'programme') {
                if ($match['hall'] !== '') {
                    $line .= ' — ' . $match['hall'];
                }
                $line .= ' — ' . __('à venir', 'bbc-coss-basketplan');
            } else {
                $line .= ' — ' . ($match['result'] !== '' ? $match['result'] : __('score non saisi', 'bbc-coss-basketplan'));
            }
            $html .= '<li class="bbc-semaine-item bbc-matchs-' . esc_attr($match['status']) . '">' . esc_html($line) . '</li>';
        }
        $html .= '</ul>';
    }
    return $html . '</div>';
}

add_action('wp_head', 'bbc_basketplan_print_styles');
function bbc_basketplan_print_styles() {
    echo '<style id="bbc-coss-basketplan-styles">'
        . '.bbc-matchs-equipe, .bbc-semaine-club { color: #222222; font-family: Arial, Helvetica, sans-serif; font-size: inherit; line-height: inherit; }'
        . '.bbc-matchs-title, .bbc-semaine-equipe { color: #222222; font-family: Arial, Helvetica, sans-serif; font-weight: 700; }'
        . '.bbc-semaine-periode { color: #222222; font-family: Arial, Helvetica, sans-serif; }'
        . '.bbc-matchs-table { border-collapse: collapse; width: 100%; table-layout: fixed; color: #222222; font-family: Arial, Helvetica, sans-serif; font-size: inherit; }'
        . '.bbc-matchs-equipe table.bbc-matchs-table th, .bbc-matchs-equipe table.bbc-matchs-table td { padding: 6px 10px; border-bottom: 1px solid #dddddd; text-align: left; vertical-align: middle; color: #222222; font-family: Arial, Helvetica, sans-serif; font-size: inherit; overflow-wrap: break-word; }'
        . '.bbc-matchs-equipe table.bbc-matchs-table thead th { font-weight: 700; border-bottom: 2px solid #bbbbbb; }'
        . '.bbc-semaine-liste { list-style: none; padding-left: 0; font-family: Arial, Helvetica, sans-serif; }'
        . '.bbc-semaine-item { color: #222222; padding: 4px 0; border-bottom: 1px solid #eeeeee; font-family: Arial, Helvetica, sans-serif; font-size: inherit; }'
        . '@media (max-width: 767px) {'
        . '.bbc-matchs-equipe table.bbc-matchs-table thead { display: none; }'
        . '.bbc-matchs-equipe table.bbc-matchs-table, .bbc-matchs-equipe table.bbc-matchs-table tbody, .bbc-matchs-equipe table.bbc-matchs-table tr, .bbc-matchs-equipe table.bbc-matchs-table td { display: block; width: 100%; }'
        . '.bbc-matchs-equipe table.bbc-matchs-table tr { margin-bottom: 12px; border: 1px solid #dddddd; padding: 4px 0; }'
        . '.bbc-matchs-equipe table.bbc-matchs-table td { border-bottom: none; text-align: left; }'
        . '.bbc-matchs-equipe table.bbc-matchs-table td::before { content: attr(data-label) ": "; font-weight: 700; }'
        . '}'
        . '</style>';
}
