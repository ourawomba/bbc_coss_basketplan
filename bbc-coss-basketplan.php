<?php
/**
 * Plugin Name: BBC Basketplan
 * Description: Affiche les matchs du club depuis la base WordPress, synchronisés par le Raspberry Pi collecteur via l'API REST (flux unidirectionnel Pi -> WordPress).
 * Version: 1.1.6
 * Requires PHP: 7.4
 * Text Domain: bbc-coss-basketplan
 * Domain Path: /languages
 * Author: BBC Cossonay
 */

if (!defined('ABSPATH')) {
    exit;
}

define('BBC_BASKETPLAN_VERSION', '1.1.6');
define('BBC_BASKETPLAN_PLUGIN_FILE', __FILE__);
define('BBC_BASKETPLAN_PLUGIN_DIR', plugin_dir_path(__FILE__));

require_once BBC_BASKETPLAN_PLUGIN_DIR . 'includes/cpt.php';
require_once BBC_BASKETPLAN_PLUGIN_DIR . 'includes/rest.php';
require_once BBC_BASKETPLAN_PLUGIN_DIR . 'includes/shortcodes.php';

register_activation_hook(__FILE__, 'bbc_basketplan_activate');
function bbc_basketplan_activate() {
    bbc_basketplan_register_cpt();
    bbc_basketplan_register_taxonomy();
    flush_rewrite_rules();
}

register_deactivation_hook(__FILE__, 'bbc_basketplan_deactivate');
function bbc_basketplan_deactivate() {
    flush_rewrite_rules();
}

add_action('init', 'bbc_basketplan_load_textdomain');
function bbc_basketplan_load_textdomain() {
    load_plugin_textdomain('bbc-coss-basketplan', false, dirname(plugin_basename(BBC_BASKETPLAN_PLUGIN_FILE)) . '/languages');
}
